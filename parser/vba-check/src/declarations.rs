//! Reads the declarations of the module, and checks them.

use std::collections::HashSet;
use std::collections::hash_map::{Entry as MapEntry, HashMap};

use vba_syntax::{NodeId, NodeKind};

use crate::name::Name;
use crate::problem::{Problem, ProblemKind};
use crate::symbols::{
	Array, Callable, CallableId, CallableKind, Definition, Entry, Module, Property, Reader, Symbol,
	Type, TypeEntry,
};
use crate::{Line, ModuleKind};

/// The most parameters that a procedure can have.
pub(crate) const MOST_PARAMETERS: usize = 60;

pub(crate) struct Declarations<'a, 'p> {
	reader: Reader<'a>,
	kind: ModuleKind,
	module: Module<'a>,
	problems: &'p mut Vec<Problem>,
	/// The names of the public declarations and the types they use, to check when all the types are
	/// known.
	public_types: Vec<(NodeId, Type<'a>)>,
	/// The `Enum` whose members are being read.
	open_type: Option<Name<'a>>,
	/// The members of all the `Enum`.
	enum_members: HashSet<Name<'a>>,
}

impl<'a, 'p> Declarations<'a, 'p> {
	pub(crate) fn new(
		reader: Reader<'a>,
		name: Option<Name<'a>>,
		kind: ModuleKind,
		problems: &'p mut Vec<Problem>,
	) -> Self {
		Declarations {
			reader,
			kind,
			module: Module {
				name,
				kind,
				is_complete: true,
				is_explicit: false,
				// The value for the others is in an attribute
				has_instance: matches!(kind, ModuleKind::Document | ModuleKind::Form),
				interfaces: Vec::new(),
				event_variables: Vec::new(),
				symbols: HashMap::new(),
				types: HashMap::new(),
				events: HashMap::new(),
				callables: Vec::new(),
				default_member: None,
				is_creatable: true,
			},
			problems,
			public_types: Vec::new(),
			open_type: None,
			enum_members: HashSet::new(),
		}
	}

	fn report(&mut self, kind: ProblemKind, node: NodeId) {
		self.problems
			.push(Problem::at(kind, self.reader.tree, node));
	}

	fn start(&self, node: NodeId) -> u32 {
		self.reader.tree.node(node).start
	}

	fn has_word(&self, line: Line, name: NodeId, words: &[&str]) -> bool {
		words
			.iter()
			.any(|word| self.reader.has_word(line.node, name, word))
	}

	/// The lines before the first procedure.
	pub(crate) fn read_head(&mut self, lines: &[Line]) {
		let mut options = HashSet::new();
		if lines.iter().any(|line| line.is_wrong) {
			self.module.is_complete = false;
		}
		for line in lines.iter().filter(|line| !line.is_wrong) {
			let name = self.reader.child(line.node, NodeKind::Name);
			match (line.kind, name) {
				(NodeKind::OptionDirective, _) => self.option(*line, &mut options),
				(NodeKind::Attribute, _) => self.attribute(*line),
				(NodeKind::ImplementsDirective, _) => self.implements(*line),
				(NodeKind::VariableDeclaration, _) => self.variables(*line),
				(NodeKind::ConstDeclaration, _) => self.constants(*line),
				(NodeKind::DeclareStatement, Some(name)) => self.declare(*line, name),
				(NodeKind::EventDeclaration, Some(name)) => self.event(*line, name),
				(NodeKind::TypeDeclaration | NodeKind::EnumDeclaration, Some(name)) => {
					self.type_definition(*line, name);
				}
				(NodeKind::TypeMember, Some(name)) => self.type_member(*line, name),
				(NodeKind::EnumMember, Some(name)) => self.enum_member(name),
				(NodeKind::EndClause, _) => self.open_type = None,
				_ => {}
			}
		}
	}

	/// The attributes have the name of a class, and whether it has an object of its own.
	fn attribute(&mut self, line: Line) {
		let text = self.reader.tree.text(line.node, self.reader.code);
		let Some((name, value)) = text.split_once('=') else {
			return;
		};
		let value = value.trim();
		match name.split_ascii_whitespace().nth(1) {
			Some("VB_PredeclaredId") => {
				self.module.has_instance |= value.eq_ignore_ascii_case("True");
			}
			Some("VB_Name") => {
				let quoted = value
					.strip_prefix('"')
					.and_then(|text| text.strip_suffix('"'));
				self.module.name = self.module.name.or(quoted.map(Name));
			}
			_ => {}
		}
	}

	fn implements(&mut self, line: Line) {
		self.only_in_objects(line.node);
		if let Some(id) = self.reader.child(line.node, NodeKind::TypeName) {
			let ty = self.reader.type_name(id);
			self.module.interfaces.push((id, ty));
		}
	}

	fn only_in_objects(&mut self, node: NodeId) {
		if !self.kind.is_object() {
			self.report(ProblemKind::OnlyInObjects, node);
		}
	}

	/// Reports a public declaration that must be private in the module of an object.
	fn not_public(&mut self, name: NodeId, is_public: bool) {
		if is_public && self.kind.is_object() {
			self.report(ProblemKind::NotPublic, name);
		}
	}

	fn option(&mut self, line: Line, options: &mut HashSet<&'static str>) {
		let text = self.reader.tree.text(line.node, self.reader.code);
		let Some(word) = text.split_ascii_whitespace().nth(1) else {
			return;
		};
		let names = ["Explicit", "Base", "Compare", "Private"];
		let found = names.iter().find(|name| name.eq_ignore_ascii_case(word));
		if let Some(name) = found {
			self.module.is_explicit |= *name == "Explicit";
			if !options.insert(*name) {
				self.report(ProblemKind::DuplicateOption, line.node);
			}
			if *name == "Private" && self.kind.is_object() {
				self.report(ProblemKind::NotInObjects, line.node);
			}
		}
	}

	/// Adds a name to the module. Properties are added with their other parts.
	fn add(&mut self, name_node: NodeId, symbol: Symbol<'a>, is_public: bool) {
		let name = self.reader.name(name_node);
		let entry = Entry {
			symbol,
			start: self.start(name_node),
			is_public,
		};
		match self.module.symbols.entry(name) {
			MapEntry::Vacant(place) => {
				place.insert(entry);
			}
			MapEntry::Occupied(mut place) => {
				if let (Symbol::Property(known), Symbol::Property(new)) =
					(place.get().symbol, symbol)
					&& let Some(merged) = merge(known, new)
				{
					let known = place.get_mut();
					known.symbol = Symbol::Property(merged);
					known.is_public |= is_public;
					return;
				}
				place.get_mut().symbol = Symbol::Ambiguous;
				self.report(ProblemKind::DuplicateName, name_node);
			}
		}
	}

	fn variables(&mut self, line: Line) {
		let tree = self.reader.tree;
		let nodes = tree.children(line.node);
		for node in nodes.filter(|&node| tree.node(node).kind == NodeKind::Variable) {
			let Some(name) = self.reader.child(node, NodeKind::Name) else {
				continue;
			};
			let shape = self.reader.shape(node, name);
			let is_public = self.has_word(line, name, &["Public", "Global"]);
			self.add(name, Symbol::Variable(shape), is_public);
			if is_public {
				self.public_types.push((name, shape.ty));
			}
			// `String * 5` has another child after the type
			let clause = self.reader.child(node, NodeKind::AsClause);
			let has_length = clause.is_some_and(|clause| tree.children(clause).count() > 1);
			let is_special = shape.array != Array::No || has_length;
			let is_global = self.has_word(line, name, &["Global"]);
			self.not_public(name, is_public && (is_special || is_global));
			if self.reader.has_word(node, name, "WithEvents") {
				self.only_in_objects(name);
				self.module.event_variables.push((name, shape));
			}
		}
	}

	fn constants(&mut self, line: Line) {
		let tree = self.reader.tree;
		for node in tree.children(line.node) {
			if let Some(name) = self.reader.child(node, NodeKind::Name) {
				let is_public = self.has_word(line, name, &["Public", "Global"]);
				self.add(name, Symbol::Constant, is_public);
				self.not_public(name, is_public);
			}
		}
	}

	fn declare(&mut self, line: Line, name: NodeId) {
		let kind = match self.has_word(line, name, &["Function"]) {
			true => CallableKind::Function,
			false => CallableKind::Sub,
		};
		let is_public = !self.has_word(line, name, &["Private"]);
		if let Some(callable) = self.reader.callable(line.node, kind) {
			let id = self.add_callable(callable);
			self.add(name, Symbol::Procedure(id), is_public);
		}
		self.not_public(name, is_public);
	}

	fn add_callable(&mut self, callable: Callable<'a>) -> CallableId {
		self.module.callables.push(callable);
		CallableId {
			home: self.reader.home,
			index: self.module.callables.len() - 1,
		}
	}

	fn event(&mut self, line: Line, name_node: NodeId) {
		self.only_in_objects(line.node);
		let Some(callable) = self.reader.callable(line.node, CallableKind::Event) else {
			return;
		};
		for parameter in &callable.parameters {
			self.public_types.push((name_node, parameter.shape.ty));
		}
		let id = self.add_callable(callable);
		let name = self.reader.name(name_node);
		if self.module.events.insert(name, id).is_some() {
			self.report(ProblemKind::DuplicateName, name_node);
		}
	}

	fn type_definition(&mut self, line: Line, name_node: NodeId) {
		let name = self.reader.name(name_node);
		let is_public = !self.has_word(line, name_node, &["Private"]);
		let is_record = line.kind == NodeKind::TypeDeclaration;
		let entry = TypeEntry {
			definition: match is_record {
				true => Definition::Record(HashMap::new()),
				false => Definition::Enum(HashSet::new()),
			},
			name_node,
			start: self.start(name_node),
			is_public,
		};
		if self.module.types.insert(name, entry).is_some() {
			self.report(ProblemKind::DuplicateName, name_node);
		}
		self.not_public(name_node, is_public && is_record);
		self.open_type = Some(name);
	}

	fn type_member(&mut self, line: Line, name_node: NodeId) {
		let name = self.reader.name(name_node);
		let shape = self.reader.shape(line.node, name_node);
		let entry = self
			.open_type
			.and_then(|name| self.module.types.get_mut(&name));
		if let Some(Definition::Record(members)) = entry.map(|entry| &mut entry.definition)
			&& members.insert(name, shape).is_some()
		{
			self.report(ProblemKind::DuplicateName, name_node);
		}
	}

	fn enum_member(&mut self, name_node: NodeId) {
		let name = self.reader.name(name_node);
		let entry = self
			.open_type
			.and_then(|name| self.module.types.get_mut(&name));
		let Some(entry) = entry else { return };
		let is_public = entry.is_public;
		let Definition::Enum(members) = &mut entry.definition else {
			return;
		};
		if !members.insert(name) {
			self.report(ProblemKind::DuplicateName, name_node);
			return;
		}
		if !self.enum_members.insert(name) {
			// The same name in another `Enum` is only a problem where it is used
			if let Some(entry) = self.module.symbols.get_mut(&name)
				&& matches!(entry.symbol, Symbol::Constant)
			{
				entry.symbol = Symbol::SharedMember;
				entry.is_public |= is_public;
			}
			return;
		}
		self.add(name_node, Symbol::Constant, is_public);
	}

	/// The first line of a procedure. Returns nothing if it has a mistake.
	pub(crate) fn read_procedure(&mut self, line: Line) -> Option<CallableId> {
		if line.is_wrong {
			self.module.is_complete = false;
			return None;
		}
		let callable = self.reader.callable(line.node, line.procedure()?)?;
		let name = callable.name_node;
		let is_public = !self.has_word(line, name, &["Private", "Friend"]);
		if self.has_word(line, name, &["Friend"]) {
			self.only_in_objects(line.node);
		}
		if callable.parameters.len() > MOST_PARAMETERS {
			let first_over = callable.parameters[MOST_PARAMETERS].name_node;
			self.report(ProblemKind::TooManyParameters, first_over);
		}
		if is_public {
			let types = callable
				.parameters
				.iter()
				.map(|parameter| parameter.shape.ty);
			for ty in types.chain([callable.result.ty]) {
				self.public_types.push((name, ty));
			}
		}
		let kind = callable.kind;
		let id = self.add_callable(callable);
		let mut property = Property::default();
		let symbol = match kind {
			CallableKind::PropertyGet => {
				property.read = Some(id);
				Symbol::Property(property)
			}
			CallableKind::PropertyLet => {
				property.let_value = Some(id);
				Symbol::Property(property)
			}
			CallableKind::PropertySet => {
				property.set_value = Some(id);
				Symbol::Property(property)
			}
			_ => Symbol::Procedure(id),
		};
		self.add(name, symbol, is_public);
		Some(id)
	}

	/// Checks the use of private types, and gives the declarations back.
	pub(crate) fn finish(mut self) -> Module<'a> {
		let mut reported = HashSet::new();
		for (name, ty) in std::mem::take(&mut self.public_types) {
			let Type::Named(type_name) = ty else { continue };
			let is_private = self.module.types.get(&type_name).is_some_and(|entry| {
				let is_enum = matches!(entry.definition, Definition::Enum(_));
				!entry.is_public && (is_enum || self.kind.is_object())
			});
			if is_private && reported.insert(name) {
				self.report(ProblemKind::PrivateType, name);
			}
		}
		self.module
	}
}

/// Puts the parts of a property together, unless one is there twice.
fn merge(left: Property, right: Property) -> Option<Property> {
	let one = |left: Option<CallableId>, right: Option<CallableId>| match (left, right) {
		(Some(_), Some(_)) => None,
		_ => Some(left.or(right)),
	};
	Some(Property {
		read: one(left.read, right.read)?,
		let_value: one(left.let_value, right.let_value)?,
		set_value: one(left.set_value, right.set_value)?,
	})
}
