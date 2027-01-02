//! The names of VBA, Excel and the other libraries that a project can use.
//!
//! A library is read like a module of the project, and its classes too. Since there are many, a class is
//! only read when the code uses it.

use std::collections::{HashMap, HashSet};
use std::sync::OnceLock;

use vba_syntax::{NodeId, NodeKind};

use crate::ModuleKind;
use crate::library::{Library, Part, PartKind};
use crate::name::Name;
use crate::symbols::{
	Array, Callable, CallableId, CallableKind, Definition, Entry, Module, ModuleId, Parameter,
	Property, Reader, Shape, Symbol, Type, TypeEntry,
};

/// The functions that are words of the language. Some cannot be a statement, and others have no names
/// for their arguments, so only the number of arguments is certain.
const SPECIAL: &[&str] = &[
	"Array",
	"CBool",
	"CByte",
	"CCur",
	"CDate",
	"CDbl",
	"CDec",
	"CInt",
	"CLng",
	"CLngLng",
	"CLngPtr",
	"CSng",
	"CStr",
	"CVar",
	"CVDate",
	"CVErr",
	"Error",
	"Input",
	"InputB",
	"InStr",
	"InStrB",
	"Len",
	"LenB",
	"Mid",
	"MidB",
	"ObjPtr",
	"StrComp",
	"String",
	"StrPtr",
	"VarPtr",
	"Abs",
	"Fix",
	"Int",
	"Sgn",
	"CallByName",
];

/// What code can use although no library declares it.
const LANGUAGE: &[&str] = &[
	"Debug", "LBound", "UBound", "Spc", "Tab", "Scale", "Circle", "PSet", "Line", "Me", "Any",
];

/// The modules of a library have higher numbers than the ones of a project.
const FIRST: ModuleId = 1 << 20;

/// The most `Alias` that lead to a type. Without a limit, two that refer to each other never end.
const LONGEST_ALIAS: usize = 8;

/// A module that is read when it is needed.
type Lazy<'a> = OnceLock<Box<Module<'a>>>;

/// The libraries of a project that are known, in the order where a name is looked for.
#[derive(Debug)]
pub(crate) struct Libraries<'a> {
	known: Vec<Known<'a>>,
	/// How many of them, from the first one, can be searched for a name alone. The names of the other
	/// ones can be hidden by a module or a library that is missing.
	visible: usize,
}

#[derive(Debug)]
struct Known<'a> {
	library: &'a Library<'a>,
	/// What can be used without the name of a class: functions, constants and types.
	whole: Lazy<'a>,
	/// The module of each part.
	parts: Vec<Lazy<'a>>,
}

/// The position of a library, and the one of a part in it.
#[derive(Clone, Copy, Debug)]
struct Place {
	library: usize,
	part: usize,
}

impl Place {
	fn id(self) -> ModuleId {
		whole_id(self.library) + self.part + 1
	}
}

/// What a type of a library is.
pub(crate) enum LibraryType<'p, 'a> {
	Class(ModuleId),
	Enum(&'p TypeEntry<'a>),
	Simple(Name<'a>),
	Unknown,
}

/// The number of a library itself, where its global names are.
fn whole_id(library: usize) -> ModuleId {
	(library + 1) * FIRST
}

/// Whether the number of a module is for one of a library, and not for one of the project.
pub(crate) fn is_library(id: ModuleId) -> bool {
	id >= FIRST
}

/// Whether the function is a word of the language.
pub(crate) fn is_special(name: Name) -> bool {
	SPECIAL.iter().any(|known| Name(known) == name)
}

/// Whether the name belongs to the language.
pub(crate) fn is_language(name: Name) -> bool {
	LANGUAGE.iter().any(|known| Name(known) == name)
}

impl<'a> Libraries<'a> {
	/// Without all the modules of the project, a name alone can always be the one of a module.
	pub(crate) fn new(libraries: &[Option<&'a Library<'a>>], knows_modules: bool) -> Self {
		let is_closed = |library: &Option<&Library>| library.is_some_and(Library::is_closed);
		let visible = match libraries.iter().position(|library| !is_closed(library)) {
			_ if !knows_modules => 0,
			// The names that it has are certain, but not the ones of the next library
			Some(first) => first + usize::from(libraries[first].is_some()),
			None => libraries.len(),
		};
		let known = libraries.iter().flatten().map(|library| Known {
			library,
			whole: OnceLock::new(),
			parts: library.parts().iter().map(|_| OnceLock::new()).collect(),
		});
		Libraries {
			known: known.collect(),
			visible,
		}
	}

	/// The module of a library.
	pub(crate) fn module(&self, id: ModuleId) -> Option<&Module<'a>> {
		let library = (id / FIRST).checked_sub(1)?;
		match (id % FIRST).checked_sub(1) {
			None => (library < self.known.len()).then(|| self.whole(library)),
			Some(part) => self.part(Place { library, part }),
		}
	}

	/// The library with this name.
	pub(crate) fn named(&self, name: Name) -> Option<ModuleId> {
		self.position(name).map(whole_id)
	}

	fn position(&self, name: Name) -> Option<usize> {
		self.known.iter().position(|one| one.library.is_named(name))
	}

	/// Whether a library has a type or a module with this name, or has the name itself.
	pub(crate) fn has_name(&self, name: Name) -> bool {
		let mut known = self.known.iter();
		known.any(|one| one.library.is_named(name) || one.library.index(name).is_some())
	}

	/// What a name alone means: a function, a constant or a member of a global object.
	pub(crate) fn find(&self, name: Name) -> Option<Entry<'a>> {
		(0..self.visible).find_map(|library| {
			let symbols: &HashMap<Name, Entry<'a>> = &self.whole(library).symbols;
			symbols.get(&name).copied()
		})
	}

	/// The module of functions with this name, such as `Strings` in `VBA`.
	pub(crate) fn find_module(&self, name: Name) -> Option<ModuleId> {
		(0..self.visible).find_map(|library| {
			let part = self.known[library].library.index(name)?;
			let place = Place { library, part };
			(self.kind(place) == PartKind::Module).then(|| place.id())
		})
	}

	/// The type with this name.
	pub(crate) fn find_type(&self, name: Name) -> Option<LibraryType<'_, 'a>> {
		(0..self.visible).find_map(|library| self.type_in(whole_id(library), name))
	}

	/// The type with this name in a library, from the number of the library.
	pub(crate) fn type_in(&self, library: ModuleId, name: Name) -> Option<LibraryType<'_, 'a>> {
		let library = library / FIRST - 1;
		let part = self.known[library].library.index(name)?;
		let place = match self.meaning(Place { library, part }) {
			Ok(place) => place,
			Err(Type::Simple(name)) => return Some(LibraryType::Simple(name)),
			Err(_) => return Some(LibraryType::Unknown),
		};
		Some(match self.kind(place) {
			PartKind::Enum => {
				let name = self.known[place.library].library.parts()[place.part].name;
				match self.whole(place.library).types.get(&name) {
					Some(entry) => LibraryType::Enum(entry),
					None => LibraryType::Unknown,
				}
			}
			PartKind::Class => LibraryType::Class(place.id()),
			PartKind::Module => return None,
			PartKind::Alias | PartKind::Record => LibraryType::Unknown,
		})
	}

	fn kind(&self, place: Place) -> PartKind {
		self.known[place.library].library.parts()[place.part].kind
	}

	/// What a part is after all the `Alias`: another part, or a type of the language.
	fn meaning(&self, mut place: Place) -> Result<Place, Type<'a>> {
		for _ in 0..LONGEST_ALIAS {
			if self.kind(place) != PartKind::Alias {
				return Ok(place);
			}
			let library = self.known[place.library].library;
			let reader = library.reader(whole_id(place.library));
			let part = &library.parts()[place.part];
			let mut lines = library.lines_of(part, NodeKind::AliasDeclaration);
			let clause = lines.find_map(|node| reader.child(node, NodeKind::AsClause));
			let ty = clause.map_or(Type::Unknown, |clause| reader.type_of_clause(clause));
			place = self.place(place.library, ty)?;
		}
		Err(Type::Unknown)
	}

	/// The part that a type in a library refers to, or the type if it is one of the language.
	fn place(&self, library: usize, ty: Type<'a>) -> Result<Place, Type<'a>> {
		let (library, name) = match ty {
			Type::Named(name) => (library, name),
			Type::Qualified {
				first,
				last,
				has_more: false,
			} => (self.position(first).ok_or(Type::Unknown)?, last),
			Type::Qualified { .. } | Type::Any => return Err(Type::Unknown),
			_ => return Err(ty),
		};
		let part = self.known[library].library.index(name);
		let part = part.ok_or(Type::Unknown)?;
		Ok(Place { library, part })
	}

	/// The type in a declaration, without the names of the library.
	fn type_of(&self, library: usize, ty: Type<'a>) -> Type<'a> {
		let place = self.place(library, ty);
		let place = match place.and_then(|place| self.meaning(place)) {
			Ok(place) => place,
			Err(ty) => return ty,
		};
		match self.kind(place) {
			// Its members are numbers
			PartKind::Enum => Type::Simple(Name("Long")),
			PartKind::Class => Type::Module(place.id()),
			_ => Type::Unknown,
		}
	}

	fn whole(&self, position: usize) -> &Module<'a> {
		let Known { library, whole, .. } = &self.known[position];
		let id = whole_id(position);
		whole.get_or_init(|| {
			let reader = library.reader(id);
			let mut module = empty(
				Name(library.name()),
				ModuleKind::Standard,
				library.is_closed(),
			);
			for (index, part) in library.parts().iter().enumerate() {
				match part.kind {
					PartKind::Enum => {
						let lines = library.lines_of(part, NodeKind::EnumMember);
						let names = lines.filter_map(|node| reader.child(node, NodeKind::Name));
						let members = names.map(|name| reader.name(name)).collect();
						for &name in &members {
							let constant = entry(Symbol::Constant);
							module.symbols.entry(name).or_insert(constant);
						}
						let definition = TypeEntry {
							definition: Definition::Enum(members),
							name_node: NodeId::default(),
							start: 0,
							is_public: true,
						};
						module.types.insert(part.name, definition);
					}
					PartKind::Module => self.read(position, part, id, &mut module),
					PartKind::Class => {
						if part.is_global {
							self.read(position, part, id, &mut module);
						}
						if part.has_instance {
							let shape = Shape {
								ty: Type::Module(id + index + 1),
								home: id,
								array: Array::No,
							};
							let instance = entry(Symbol::Variable(shape));
							module.symbols.entry(part.name).or_insert(instance);
						}
					}
					PartKind::Alias | PartKind::Record => {}
				}
			}
			// The one of a class with global members
			module.default_member = None;
			module.events.clear();
			Box::new(module)
		})
	}

	fn part(&self, place: Place) -> Option<&Module<'a>> {
		let Known { library, parts, .. } = self.known.get(place.library)?;
		let part = library.parts().get(place.part)?;
		Some(parts[place.part].get_or_init(|| {
			let (kind, is_complete) = match part.kind {
				PartKind::Module => (ModuleKind::Standard, library.is_closed()),
				// Excel only refuses a member that is not there if the class says that it has no others
				_ => (ModuleKind::Class, part.is_closed),
			};
			let mut module = empty(part.name, kind, is_complete);
			module.is_creatable = part.is_creatable;
			self.read(place.library, part, place.id(), &mut module);
			Box::new(module)
		}))
	}

	/// Adds the members of a part to a module.
	fn read(&self, position: usize, part: &Part, home: ModuleId, module: &mut Module<'a>) {
		let library = self.known[position].library;
		let mut members = Members {
			libraries: self,
			position,
			reader: library.reader(home),
			module,
			hidden: HashSet::new(),
			with_suffix: Vec::new(),
		};
		let attributes: Vec<_> = library
			.lines_of(part, NodeKind::Attribute)
			.filter_map(|node| library.attribute(node))
			.filter_map(|(member, name, value)| Some((member?, name, value)))
			.collect();
		for &(member, name, value) in &attributes {
			if name == Name("VB_MemberFlags") && is_restricted(value) {
				members.hidden.insert(member);
			}
		}
		for node in library.lines(part) {
			members.add(node);
		}
		members.add_short_names();
		for (member, name, value) in attributes {
			if name == Name("VB_UserMemId") && value == "0" {
				let symbol = module.symbols.get(&member).map(|entry| entry.symbol);
				module.default_member = symbol.or(module.default_member);
			}
		}
	}
}

/// Adds the lines of a part to a module.
struct Members<'m, 'a> {
	libraries: &'m Libraries<'a>,
	/// The position of the library.
	position: usize,
	reader: Reader<'a>,
	module: &'m mut Module<'a>,
	/// The members that code should not use. Nothing is certain about them.
	hidden: HashSet<Name<'a>>,
	/// The ones such as `Left$`, with their name without the symbol.
	with_suffix: Vec<(Name<'a>, Name<'a>)>,
}

impl<'a> Members<'_, 'a> {
	fn add(&mut self, node: NodeId) {
		let kind = match self.reader.tree.node(node).kind {
			NodeKind::SubDeclaration => CallableKind::Sub,
			NodeKind::FunctionDeclaration => CallableKind::Function,
			NodeKind::PropertyGetDeclaration => CallableKind::PropertyGet,
			NodeKind::PropertyLetDeclaration => CallableKind::PropertyLet,
			NodeKind::PropertySetDeclaration => CallableKind::PropertySet,
			NodeKind::EventDeclaration => CallableKind::Event,
			kind @ (NodeKind::VariableDeclaration | NodeKind::ReadOnlyDeclaration) => {
				for variable in self.reader.tree.children(node) {
					self.variable(variable, kind == NodeKind::ReadOnlyDeclaration);
				}
				return;
			}
			NodeKind::ConstDeclaration => {
				for constant in self.reader.tree.children(node) {
					if let Some(name) = self.name(constant) {
						let constant = entry(Symbol::Constant);
						self.module.symbols.insert(name, constant);
					}
				}
				return;
			}
			_ => return,
		};
		let (Some(name), Some(mut callable)) = (self.name(node), self.reader.callable(node, kind))
		else {
			return;
		};
		callable.result = self.shape(callable.result);
		for parameter in &mut callable.parameters {
			parameter.shape = self.shape(parameter.shape);
		}
		let id = self.callable(callable);
		let mut property = Property::default();
		match kind {
			CallableKind::Event => {
				self.module.events.insert(name, id);
				return;
			}
			CallableKind::PropertyGet => property.read = Some(id),
			CallableKind::PropertyLet => property.let_value = Some(id),
			CallableKind::PropertySet => property.set_value = Some(id),
			_ => {
				let procedure = entry(Symbol::Procedure(id));
				self.module.symbols.insert(name, procedure);
				return;
			}
		}
		self.property(name, property);
	}

	/// The name of a member, unless nothing is certain about it.
	fn name(&mut self, node: NodeId) -> Option<Name<'a>> {
		let node = self.reader.child(node, NodeKind::Name)?;
		let short = self.reader.name(node);
		let text = self.reader.tree.text(node, self.reader.code);
		if self.hidden.contains(&short) {
			let ambiguous = entry(Symbol::Ambiguous);
			self.module.symbols.entry(short).or_insert(ambiguous);
			return None;
		}
		if text.starts_with('[') || text == short.0 {
			return Some(short);
		}
		// `Left$` and `Left` are two functions
		self.with_suffix.push((Name(text), short));
		Some(Name(text))
	}

	/// `Left` can also be used when there is only `Left$`.
	fn add_short_names(&mut self) {
		for (name, short) in &self.with_suffix {
			if let Some(&entry) = self.module.symbols.get(name) {
				self.module.symbols.entry(*short).or_insert(entry);
			}
		}
	}

	fn callable(&mut self, callable: Callable<'a>) -> CallableId {
		self.module.callables.push(callable);
		CallableId {
			home: self.reader.home,
			index: self.module.callables.len() - 1,
		}
	}

	fn shape(&self, shape: Shape<'a>) -> Shape<'a> {
		Shape {
			ty: self.libraries.type_of(self.position, shape.ty),
			..shape
		}
	}

	/// Excel sees a variable of an object as a property.
	fn variable(&mut self, node: NodeId, is_read_only: bool) {
		let (Some(name_node), Some(name)) =
			(self.reader.child(node, NodeKind::Name), self.name(node))
		else {
			return;
		};
		let result = self.shape(self.reader.shape(node, name_node));
		let value = Parameter {
			name_node: NodeId::default(),
			name: Name(""),
			shape: result,
			is_optional: false,
			is_list: false,
			by_value: Some(true),
		};
		// Excel does not count the arguments of a member that is a variable
		let any = Parameter {
			shape: Shape {
				ty: Type::Variant,
				home: self.reader.home,
				array: Array::No,
			},
			is_list: true,
			..value
		};
		let mut add = |kind, parameters| {
			let id = self.callable(Callable {
				kind,
				node: NodeId::default(),
				name_node: NodeId::default(),
				parameters,
				is_private: false,
				is_friend: false,
				is_declare: false,
				result,
			});
			Some(id)
		};
		let mut property = Property {
			read: add(CallableKind::PropertyGet, vec![any]),
			..Property::default()
		};
		if !is_read_only {
			property.let_value = add(CallableKind::PropertyLet, vec![any, value]);
			property.set_value = add(CallableKind::PropertySet, vec![any, value]);
		}
		self.property(name, property);
	}

	/// Adds a part of a property to the other ones.
	fn property(&mut self, name: Name<'a>, property: Property) {
		let none = entry(Symbol::Property(Property::default()));
		let known = self.module.symbols.entry(name).or_insert(none);
		if let Symbol::Property(known) = &mut known.symbol {
			known.read = known.read.or(property.read);
			known.let_value = known.let_value.or(property.let_value);
			known.set_value = known.set_value.or(property.set_value);
		}
	}
}

/// Whether `VB_MemberFlags` has the flag for what code should not use. The one for what the Object
/// Browser hides changes nothing here.
fn is_restricted(value: &str) -> bool {
	let flags = u32::from_str_radix(value.trim_matches('"'), 16);
	flags.is_ok_and(|flags| flags & 1 != 0)
}

fn entry<'a>(symbol: Symbol<'a>) -> Entry<'a> {
	Entry {
		symbol,
		start: 0,
		is_public: true,
	}
}

fn empty<'a>(name: Name<'a>, kind: ModuleKind, is_complete: bool) -> Module<'a> {
	Module {
		name: Some(name),
		kind,
		is_complete,
		is_explicit: false,
		has_instance: false,
		interfaces: Vec::new(),
		event_variables: Vec::new(),
		symbols: HashMap::new(),
		types: HashMap::new(),
		events: HashMap::new(),
		callables: Vec::new(),
		default_member: None,
		is_creatable: false,
	}
}

#[cfg(test)]
mod tests {
	use super::*;

	/// The files of vbapm only use types that are in one of them.
	#[test]
	fn types_exist() {
		let files = [
			include_str!("../../../src/vba/libraries/VBA.d.vba"),
			include_str!("../../../src/vba/libraries/Excel.d.vba"),
			include_str!("../../../src/vba/libraries/stdole.d.vba"),
			include_str!("../../../src/vba/libraries/Office.d.vba"),
			include_str!("../../../src/vba/libraries/MSForms.d.vba"),
			include_str!("../tests/library/Scripting.d.vba"),
			include_str!("../../../src/vba/libraries/Word.d.vba"),
			include_str!("../../../src/vba/libraries/PowerPoint.d.vba"),
			include_str!("../../../src/vba/libraries/Access.d.vba"),
			include_str!("../../../src/vba/libraries/DAO.d.vba"),
		];
		let files = files.map(|code| Library::new(code).unwrap());
		let libraries = Libraries::new(&files.each_ref().map(Some), true);
		// All of them are closed
		assert_eq!(libraries.visible, files.len());
		for (position, library) in files.iter().enumerate() {
			let reader = library.reader(whole_id(position));
			let statements = reader.tree.statements().iter();
			let mut nodes: Vec<_> = statements.map(|statement| statement.node).collect();
			while let Some(node) = nodes.pop() {
				nodes.extend(reader.tree.children(node));
				if reader.tree.node(node).kind != NodeKind::AsClause {
					continue;
				}
				let ty = reader.type_of_clause(node);
				let is_known = match ty {
					// The objects of the VBA editor and of a database. They are not included
					Type::Qualified {
						first: Name("VBIDE" | "ADODB"),
						..
					} => true,
					Type::Named(_) | Type::Qualified { .. } => {
						libraries.place(position, ty).is_ok()
					}
					_ => true,
				};
				let text = reader.tree.text(node, reader.code);
				assert!(is_known, "{text} in {}", library.name());
			}
		}
	}
}
