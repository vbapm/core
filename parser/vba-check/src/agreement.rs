//! Checks the declarations that must agree with others, in the same module or in another one.

use vba_syntax::NodeId;

use crate::name::Name;
use crate::problem::{Problem, ProblemKind};
use crate::project::{Class, Project, Target};
use crate::symbols::{
	Array, Callable, CallableId, CallableKind, Definition, Module, Parameter, Property, Reader,
	Shape, Symbol, Type,
};
use crate::{ModuleKind, library};

struct Checker<'a, 'p> {
	reader: Reader<'a>,
	project: &'p Project<'a>,
	module: &'p Module<'a>,
	problems: &'p mut Vec<Problem>,
}

pub(crate) fn check<'a>(reader: Reader<'a>, project: &Project<'a>, problems: &mut Vec<Problem>) {
	let module = project.at(reader.home);
	let mut checker = Checker {
		reader,
		project,
		module,
		problems,
	};
	for entry in module.symbols.values() {
		if let Symbol::Property(property) = entry.symbol {
			checker.property(property);
		}
	}
	for (&name, entry) in &module.types {
		if entry.is_public
			&& project.is_repeated_enum(name)
			&& matches!(entry.definition, Definition::Enum(_))
		{
			checker.report(ProblemKind::DuplicateName, entry.name_node);
		}
	}
	checker.interfaces();
	for &(name_node, shape) in &module.event_variables {
		checker.events(name_node, shape);
	}
}

impl<'a> Checker<'a, '_> {
	fn report(&mut self, kind: ProblemKind, node: NodeId) {
		self.problems
			.push(Problem::at(kind, self.reader.tree, node));
	}

	fn report_about(&mut self, kind: ProblemKind, node: NodeId, detail: String) {
		let mut problem = Problem::at(kind, self.reader.tree, node);
		problem.detail = Some(detail);
		self.problems.push(problem);
	}

	/// The parts of a property must agree on the parameters, and `Get` and `Let` on the type.
	fn property(&mut self, property: Property) {
		let project = self.project;
		let get = |id: Option<CallableId>| id.map(|id| project.callable(id));
		let read = get(property.read);
		let value_parts = [get(property.let_value), get(property.set_value)];
		let mut first = read.map(|callable| (callable, callable.parameters.as_slice()));
		for callable in value_parts.into_iter().flatten() {
			let Some((value, indexes)) = callable.parameters.split_last() else {
				self.report(ProblemKind::PropertyMismatch, callable.name_node);
				continue;
			};
			let mut is_different = value.is_optional || value.is_list;
			if let Some((_, others)) = first {
				is_different |= others.len() != indexes.len()
					|| others.iter().zip(indexes).any(|(left, right)| {
						left.name != right.name
							|| left.by_value != right.by_value
							|| !project.is_same_shape(left.shape, right.shape)
					});
			}
			if callable.kind == CallableKind::PropertyLet {
				is_different |= read.is_some_and(|read| {
					// `Let` can take any value when `Get` gives an object
					let class = project.class(read.result);
					let is_object = matches!(class, Class::Object | Class::Other);
					let is_any = is_object && value.shape.ty == Type::Variant;
					let is_same = project.is_same_shape(read.result, value.shape);
					!is_same && !(is_any && read.result.array == value.shape.array)
				});
			} else {
				let class = project.class(value.shape);
				let is_object = !matches!(class, Class::Simple | Class::Record | Class::Enum);
				if !is_object || value.shape.array != Array::No {
					self.report(ProblemKind::NotAnObject, value.name_node);
				}
			}
			if is_different {
				self.report(ProblemKind::PropertyMismatch, callable.name_node);
			}
			first = first.or(Some((callable, indexes)));
		}
	}

	// Interfaces

	fn interfaces(&mut self) {
		let mut known = Vec::new();
		for &(node, ty) in &self.module.interfaces {
			match self.project.resolve(ty, self.reader.home) {
				Target::Module(id) if id == self.reader.home || known.contains(&id) => {
					self.report(ProblemKind::NotAnInterface, node);
				}
				Target::Module(id) => {
					known.push(id);
					let interface = self.project.at(id);
					if interface.kind != ModuleKind::Class || library::module(id).is_some() {
						continue;
					}
					// A class of the project cannot have another name before it
					if let Type::Named(name) = ty {
						self.interface(node, name, interface);
					}
				}
				Target::Procedures | Target::Record(..) | Target::Enum(..) => {
					self.report(ProblemKind::NotAnInterface, node);
				}
				_ => {}
			}
		}
	}

	/// The class must have all the members of the interface.
	fn interface(&mut self, node: NodeId, name: Name<'a>, interface: &Module<'a>) {
		let mut members: Vec<_> = interface.symbols.iter().collect();
		// The order of a map changes each time
		members.sort_unstable_by_key(|(_, entry)| entry.start);
		for (member, entry) in members {
			let own_name = format!("{}_{}", name.0, member.0);
			let own = self.module.symbols.get(&Name(&own_name)).copied();
			let own = own.map(|entry| entry.symbol);
			if matches!(own, Some(Symbol::Ambiguous)) {
				continue;
			}
			match entry.symbol {
				Symbol::Procedure(id) if entry.is_public => {
					let own = match own {
						Some(Symbol::Procedure(own)) => Some(own),
						_ => None,
					};
					self.implementation(node, id, own, own_name);
				}
				Symbol::Property(parts) => {
					let own = match own {
						Some(Symbol::Property(own)) => own,
						_ => Property::default(),
					};
					for (id, own) in [
						(parts.read, own.read),
						(parts.let_value, own.let_value),
						(parts.set_value, own.set_value),
					] {
						if let Some(id) = id.filter(|&id| self.is_public(id)) {
							self.implementation(node, id, own, own_name.clone());
						}
					}
				}
				Symbol::Variable(shape) if entry.is_public => {
					let own = match own {
						Some(Symbol::Property(own)) => own,
						_ => Property::default(),
					};
					self.variable(node, shape, own, own_name);
				}
				_ => {}
			}
		}
	}

	fn is_public(&self, id: CallableId) -> bool {
		let callable = self.project.callable(id);
		!callable.is_private && !callable.is_friend
	}

	/// Compares a procedure of an interface with the one that implements it.
	fn implementation(
		&mut self,
		node: NodeId,
		wanted: CallableId,
		own: Option<CallableId>,
		own_name: String,
	) {
		let project = self.project;
		let wanted = project.callable(wanted);
		let Some(own) = own.map(|id| project.callable(id)) else {
			// The line that declares it can have a mistake
			if self.module.is_complete {
				let kind = wanted.kind.words();
				let detail = format!("{kind} {own_name}");
				self.report_about(ProblemKind::MissingImplementation, node, detail);
			}
			return;
		};
		if !self.is_same_header(wanted, own) {
			self.report(ProblemKind::OtherHeader, own.name_node);
		}
	}

	/// Whether two procedures have the same kind, parameters and result. The names can differ.
	fn is_same_header(&self, left: &Callable<'a>, right: &Callable<'a>) -> bool {
		let has_result = |callable: &Callable| {
			matches!(
				callable.kind,
				CallableKind::Function | CallableKind::PropertyGet
			)
		};
		left.kind == right.kind
			&& self.has_same_parameters(left, right)
			&& (!has_result(left) || self.project.is_same_shape(left.result, right.result))
	}

	fn has_same_parameters(&self, left: &Callable<'a>, right: &Callable<'a>) -> bool {
		let is_same = |(left, right): (&Parameter<'a>, &Parameter<'a>)| {
			let is_known = left.by_value.is_some() && right.by_value.is_some();
			(!is_known || left.by_value == right.by_value)
				&& left.is_optional == right.is_optional
				&& self.project.is_same_shape(left.shape, right.shape)
		};
		left.parameters.len() == right.parameters.len()
			&& left.parameters.iter().zip(&right.parameters).all(is_same)
	}

	/// A public variable of an interface needs a property that reads and changes it.
	fn variable(&mut self, node: NodeId, shape: Shape<'a>, own: Property, own_name: String) {
		let (needs_let, needs_set) = match self.project.resolve(shape.ty, shape.home) {
			Target::Variant => (true, true),
			Target::Object | Target::Module(_) => (false, true),
			Target::Simple(_) | Target::Enum(..) => (true, false),
			// It can be a class or an `Enum`
			_ => (false, false),
		};
		if !self.module.is_complete {
			return;
		}
		for (is_missing, kind) in [
			(own.read.is_none(), CallableKind::PropertyGet),
			(
				needs_let && own.let_value.is_none(),
				CallableKind::PropertyLet,
			),
			(
				needs_set && own.set_value.is_none(),
				CallableKind::PropertySet,
			),
		] {
			if is_missing {
				let detail = format!("{} {own_name}", kind.words());
				self.report_about(ProblemKind::MissingImplementation, node, detail);
			}
		}
	}

	// Events

	/// The class of a variable with `WithEvents` must have events, and the procedures that react to
	/// them must have the same parameters.
	fn events(&mut self, name_node: NodeId, shape: Shape<'a>) {
		let Target::Module(id) = self.project.resolve(shape.ty, shape.home) else {
			return;
		};
		let class: &Module = self.project.at(id);
		if class.kind != ModuleKind::Class {
			return;
		}
		if class.events.is_empty() {
			if class.is_complete && library::module(id).is_none() {
				self.report(ProblemKind::NoEvents, name_node);
			}
			return;
		}
		let variable = self.reader.name(name_node);
		let mut events: Vec<_> = class.events.iter().collect();
		events.sort_unstable_by_key(|(_, id)| id.index);
		for (event, &id) in events {
			let own_name = format!("{}_{}", variable.0, event.0);
			let own = self.module.symbols.get(&Name(&own_name));
			let Some(Symbol::Procedure(own)) = own.map(|entry| entry.symbol) else {
				continue;
			};
			let (event, own) = (self.project.callable(id), self.project.callable(own));
			if own.kind != CallableKind::Sub || !self.has_same_parameters(event, own) {
				self.report(ProblemKind::OtherHeader, own.name_node);
			}
		}
	}
}
