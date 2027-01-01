//! The names of VBA, Excel and the other libraries that a project can use.
//!
//! The declaration files in `data` come from the libraries themselves, see `data/read-libraries.ps1`.
//! Their format is in `docs/design/library-declarations.md`. A library is read like a module of the
//! project, and its classes too. Since there are many, a class is only read when the code uses it.

use std::collections::{HashMap, HashSet};
use std::ops::Range;
use std::sync::{LazyLock, OnceLock};

use vba_syntax::{Constants, NodeId, NodeKind, SyntaxTree, parse_declarations};

use crate::ModuleKind;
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

/// The libraries that are known.
static LIBRARIES: [LazyLock<Library>; 6] = [
	LazyLock::new(|| Library::new(0, include_str!("../data/VBA.d.vba"))),
	LazyLock::new(|| Library::new(1, include_str!("../data/Excel.d.vba"))),
	LazyLock::new(|| Library::new(2, include_str!("../data/stdole.d.vba"))),
	LazyLock::new(|| Library::new(3, include_str!("../data/Office.d.vba"))),
	LazyLock::new(|| Library::new(4, include_str!("../data/MSForms.d.vba"))),
	LazyLock::new(|| Library::new(5, include_str!("../data/Scripting.d.vba"))),
];

const NAMES: [&str; 6] = ["VBA", "Excel", "stdole", "Office", "MSForms", "Scripting"];

/// The modules of a library have higher numbers than the ones of a project.
const FIRST: ModuleId = 1 << 20;

/// The most `Alias` that lead to a type. Without a limit, two that refer to each other never end.
const LONGEST_ALIAS: usize = 8;

pub(crate) struct Library {
	position: usize,
	code: &'static str,
	tree: SyntaxTree,
	name: Name<'static>,
	/// Whether it has no other names than the ones in the file.
	is_closed: bool,
	parts: Vec<Part>,
	by_name: HashMap<Name<'static>, usize>,
	/// What can be used without the name of a class: functions, constants and types.
	whole: OnceLock<Module<'static>>,
}

impl std::fmt::Debug for Library {
	fn fmt(&self, formatter: &mut std::fmt::Formatter) -> std::fmt::Result {
		formatter.write_str(self.name.0)
	}
}

#[derive(Clone, Copy, Debug, PartialEq, Eq)]
enum PartKind {
	Enum,
	Module,
	Class,
	Alias,
	/// `Type`. Nothing is checked about it yet.
	Record,
}

/// An `Enum`, a class or another part of a library.
struct Part {
	kind: PartKind,
	name: Name<'static>,
	/// The position of its statements, without the first line.
	lines: Range<usize>,
	is_closed: bool,
	is_creatable: bool,
	/// Whether its members can be used without an object.
	is_global: bool,
	/// Whether its name is also an object.
	has_instance: bool,
	module: OnceLock<Module<'static>>,
}

/// What a name in a library refers to.
enum Meaning {
	Part(&'static Library, usize),
	/// A type of the language.
	Type(Type<'static>),
}

/// What a type of a library is.
pub(crate) enum LibraryType {
	Class(ModuleId),
	Enum(&'static TypeEntry<'static>),
	Simple(Name<'static>),
	Unknown,
}

/// The library with this name, if it is known.
pub(crate) fn library(name: &str) -> Option<&'static Library> {
	let name = Name(name);
	let position = NAMES.iter().position(|&known| Name(known) == name)?;
	Some(&LIBRARIES[position])
}

/// A module of a library, if the number is not for one of the project.
pub(crate) fn module(id: ModuleId) -> Option<&'static Module<'static>> {
	let library = LIBRARIES.get((id / FIRST).checked_sub(1)?)?;
	match (id % FIRST).checked_sub(1) {
		None => Some(library.whole()),
		Some(part) => library.part(part),
	}
}

/// Whether the function is a word of the language.
pub(crate) fn is_special(name: Name) -> bool {
	SPECIAL.iter().any(|known| Name(known) == name)
}

/// Whether the name belongs to the language.
pub(crate) fn is_language(name: Name) -> bool {
	LANGUAGE.iter().any(|known| Name(known) == name)
}

impl Library {
	fn new(position: usize, code: &'static str) -> Self {
		// It only fails for more than 4 GB
		let tree = parse_declarations(code, &Constants::default()).unwrap_or_default();
		let mut library = Library {
			position,
			code,
			tree,
			name: Name(""),
			is_closed: false,
			parts: Vec::new(),
			by_name: HashMap::new(),
			whole: OnceLock::new(),
		};
		for index in 0..library.tree.statements().len() {
			library.add(index);
		}
		library
	}

	/// Adds a statement to the part that it belongs to, or a new part.
	fn add(&mut self, index: usize) {
		if !self.is_active(index) {
			return;
		}
		let statement = self.tree.statements()[index];
		let kind = match self.tree.node(statement.node).kind {
			NodeKind::EnumDeclaration => PartKind::Enum,
			NodeKind::ModuleDeclaration => PartKind::Module,
			NodeKind::ClassDeclaration => PartKind::Class,
			NodeKind::AliasDeclaration => PartKind::Alias,
			NodeKind::TypeDeclaration => PartKind::Record,
			kind => {
				let part = match statement.block {
					Some(_) => self.parts.last_mut(),
					None => None,
				};
				if let Some(part) = part {
					part.lines.end = index + 1;
				}
				if kind == NodeKind::Attribute {
					self.add_attribute(statement.node, statement.block.is_some());
				}
				return;
			}
		};
		let Some(name) = self.tree.child(statement.node, NodeKind::Name) else {
			return;
		};
		let name = Name(self.tree.name(name, self.code));
		// The line of an `Alias` is all there is
		let start = index + usize::from(kind != PartKind::Alias);
		self.by_name.insert(name, self.parts.len());
		self.parts.push(Part {
			kind,
			name,
			lines: start..index + 1,
			is_closed: false,
			is_creatable: false,
			is_global: false,
			has_instance: false,
			module: OnceLock::new(),
		});
	}

	/// Reads an attribute of the library or of its last part.
	fn add_attribute(&mut self, node: NodeId, is_in_part: bool) {
		let Some((None, name, value)) = attribute(&self.tree, self.code, node) else {
			return;
		};
		let is_true = value.eq_ignore_ascii_case("True");
		let part = self.parts.last_mut().filter(|_| is_in_part);
		let is = |known| name == Name(known);
		match part {
			None if is("VB_Name") => self.name = Name(value.trim_matches('"')),
			None if is("Lib_Closed") => self.is_closed = is_true,
			Some(part) if is("Lib_Closed") => part.is_closed = is_true,
			Some(part) if is("VB_Creatable") => part.is_creatable = is_true,
			Some(part) if is("VB_GlobalNameSpace") => part.is_global = is_true,
			Some(part) if is("VB_PredeclaredId") => part.has_instance = is_true,
			_ => {}
		}
	}

	/// Whether `#If` keeps a statement.
	fn is_active(&self, index: usize) -> bool {
		let branch = self.tree.statements()[index].branch;
		branch.is_none_or(|id| self.tree.branch(id).is_active)
	}

	pub(crate) fn is_named(&self, name: Name) -> bool {
		self.name == name
	}

	/// Whether a name that is not in the library does not exist.
	pub(crate) fn is_closed(&self) -> bool {
		self.is_closed
	}

	/// The number of the library itself, where its global names are.
	pub(crate) fn id(&self) -> ModuleId {
		(self.position + 1) * FIRST
	}

	fn reader(&'static self, home: ModuleId) -> Reader<'static> {
		Reader {
			code: self.code,
			tree: &self.tree,
			default_type: Type::Unknown,
			lowest_index: 0,
			home,
			is_library: true,
		}
	}

	/// What can be used without the name of a class: functions, constants and types.
	pub(crate) fn whole(&'static self) -> &'static Module<'static> {
		self.whole.get_or_init(|| {
			let reader = self.reader(self.id());
			let mut module = empty(self.name, ModuleKind::Standard, self.is_closed);
			for (index, part) in self.parts.iter().enumerate() {
				match part.kind {
					PartKind::Enum => {
						let lines = self.lines(part, NodeKind::EnumMember);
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
					PartKind::Module => self.read(part, self.id(), &mut module),
					PartKind::Class => {
						if part.is_global {
							self.read(part, self.id(), &mut module);
						}
						if part.has_instance {
							let shape = Shape {
								ty: Type::Module(self.id() + index + 1),
								home: self.id(),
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
			module
		})
	}

	fn index(&'static self, name: Name) -> Option<usize> {
		// The names of the parts live as long as the program, and the other one does not
		let by_name: &HashMap<Name, usize> = &self.by_name;
		by_name.get(&name).copied()
	}

	/// The module of functions with this name, such as `Strings` in `VBA`.
	pub(crate) fn module_named(&'static self, name: Name) -> Option<ModuleId> {
		let index = self.index(name)?;
		(self.parts[index].kind == PartKind::Module).then(|| self.id() + index + 1)
	}

	pub(crate) fn find_type(&'static self, name: Name) -> Option<LibraryType> {
		let (library, index) = match self.meaning(self.index(name)?) {
			Meaning::Part(library, index) => (library, index),
			Meaning::Type(Type::Simple(name)) => return Some(LibraryType::Simple(name)),
			Meaning::Type(_) => return Some(LibraryType::Unknown),
		};
		let part = &library.parts[index];
		Some(match part.kind {
			PartKind::Enum => match library.whole().types.get(&part.name) {
				Some(entry) => LibraryType::Enum(entry),
				None => LibraryType::Unknown,
			},
			PartKind::Class => LibraryType::Class(library.id() + index + 1),
			PartKind::Module => return None,
			PartKind::Alias | PartKind::Record => LibraryType::Unknown,
		})
	}

	/// What a part is, after all the `Alias`.
	fn meaning(&'static self, index: usize) -> Meaning {
		let (mut library, mut index) = (self, index);
		for _ in 0..LONGEST_ALIAS {
			let part = &library.parts[index];
			if part.kind != PartKind::Alias {
				return Meaning::Part(library, index);
			}
			let reader = library.reader(library.id());
			let mut lines = library.lines(part, NodeKind::AliasDeclaration);
			let clause = lines.find_map(|node| reader.child(node, NodeKind::AsClause));
			let ty = clause.map_or(Type::Unknown, |clause| reader.type_of_clause(clause));
			match library.named(ty) {
				Ok(found) => (library, index) = found,
				Err(ty) => return Meaning::Type(ty),
			}
		}
		Meaning::Type(Type::Unknown)
	}

	/// The part that a type refers to, or the type if it is one of the language.
	fn named(&'static self, ty: Type<'static>) -> Result<(&'static Library, usize), Type<'static>> {
		let (library, name) = match ty {
			Type::Named(name) => (self, name),
			Type::Qualified {
				first,
				last,
				has_more: false,
			} => match library(first.0) {
				Some(library) => (library, last),
				None => return Err(Type::Unknown),
			},
			Type::Qualified { .. } | Type::Any => return Err(Type::Unknown),
			_ => return Err(ty),
		};
		let index = library.index(name).ok_or(Type::Unknown)?;
		Ok((library, index))
	}

	/// The type in a declaration, without the names of the library.
	fn type_of(&'static self, ty: Type<'static>) -> Type<'static> {
		let (library, index) = match self.named(ty) {
			Ok((library, index)) => match library.meaning(index) {
				Meaning::Part(library, index) => (library, index),
				Meaning::Type(ty) => return ty,
			},
			Err(ty) => return ty,
		};
		match library.parts[index].kind {
			// Its members are numbers
			PartKind::Enum => Type::Simple(Name("Long")),
			PartKind::Class => Type::Module(library.id() + index + 1),
			_ => Type::Unknown,
		}
	}

	fn part(&'static self, index: usize) -> Option<&'static Module<'static>> {
		let part = self.parts.get(index)?;
		Some(part.module.get_or_init(|| {
			let (kind, is_complete) = match part.kind {
				PartKind::Module => (ModuleKind::Standard, self.is_closed),
				// Excel only refuses a member that is not there if the class says that it has no others
				_ => (ModuleKind::Class, part.is_closed),
			};
			let mut module = empty(part.name, kind, is_complete);
			module.is_creatable = part.is_creatable;
			self.read(part, self.id() + index + 1, &mut module);
			module
		}))
	}

	/// The statements of a part that are of some kind.
	fn lines(&'static self, part: &Part, kind: NodeKind) -> impl Iterator<Item = NodeId> {
		self.all_lines(part)
			.filter(move |&node| self.tree.node(node).kind == kind)
	}

	fn all_lines(&'static self, part: &Part) -> impl Iterator<Item = NodeId> {
		let lines = part.lines.clone().filter(|&index| self.is_active(index));
		lines.map(|index| self.tree.statements()[index].node)
	}

	/// Adds the members of a part to a module.
	fn read(&'static self, part: &Part, home: ModuleId, module: &mut Module<'static>) {
		let mut members = Members {
			library: self,
			reader: self.reader(home),
			module,
			hidden: HashSet::new(),
			with_suffix: Vec::new(),
		};
		let attributes = self.lines(part, NodeKind::Attribute);
		let attributes: Vec<_> = attributes
			.filter_map(|node| attribute(&self.tree, self.code, node))
			.filter_map(|(member, name, value)| Some((member?, name, value)))
			.collect();
		for &(member, name, value) in &attributes {
			if name == Name("VB_MemberFlags") && is_restricted(value) {
				members.hidden.insert(member);
			}
		}
		for node in self.all_lines(part) {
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
struct Members<'m> {
	library: &'static Library,
	reader: Reader<'static>,
	module: &'m mut Module<'static>,
	/// The members that code should not use. Nothing is certain about them.
	hidden: HashSet<Name<'static>>,
	/// The ones such as `Left$`, with their name without the symbol.
	with_suffix: Vec<(Name<'static>, Name<'static>)>,
}

impl Members<'_> {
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
	fn name(&mut self, node: NodeId) -> Option<Name<'static>> {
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

	fn callable(&mut self, callable: Callable<'static>) -> CallableId {
		self.module.callables.push(callable);
		CallableId {
			home: self.reader.home,
			index: self.module.callables.len() - 1,
		}
	}

	fn shape(&self, shape: Shape<'static>) -> Shape<'static> {
		Shape {
			ty: self.library.type_of(shape.ty),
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
	fn property(&mut self, name: Name<'static>, property: Property) {
		let none = entry(Symbol::Property(Property::default()));
		let known = self.module.symbols.entry(name).or_insert(none);
		if let Symbol::Property(known) = &mut known.symbol {
			known.read = known.read.or(property.read);
			known.let_value = known.let_value.or(property.let_value);
			known.set_value = known.set_value.or(property.set_value);
		}
	}
}

/// The member that an attribute is about if there is one, its name and its value.
fn attribute<'a>(
	tree: &SyntaxTree,
	code: &'a str,
	node: NodeId,
) -> Option<(Option<Name<'a>>, Name<'a>, &'a str)> {
	let mut parts = tree.children(node);
	let first = Name(tree.name(parts.next()?, code));
	let second = parts.next()?;
	match tree.node(second).kind {
		NodeKind::Name => {
			let value = tree.text(parts.next()?, code);
			Some((Some(first), Name(tree.name(second, code)), value))
		}
		_ => Some((None, first, tree.text(second, code))),
	}
}

/// Whether `VB_MemberFlags` has the flag for what code should not use. The one for what the Object
/// Browser hides changes nothing here.
fn is_restricted(value: &str) -> bool {
	let flags = u32::from_str_radix(value.trim_matches('"'), 16);
	flags.is_ok_and(|flags| flags & 1 != 0)
}

fn entry(symbol: Symbol<'static>) -> Entry<'static> {
	Entry {
		symbol,
		start: 0,
		is_public: true,
	}
}

fn empty(name: Name<'static>, kind: ModuleKind, is_complete: bool) -> Module<'static> {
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

	fn read(code: &'static str) -> &'static Library {
		let library = Library::new(0, code);
		assert_eq!(library.tree.errors(), &[]);
		Box::leak(Box::new(library))
	}

	/// The class with this name, also after an `Alias`.
	#[track_caller]
	fn class(library: &'static Library, name: &str) -> &'static Module<'static> {
		match library.find_type(Name(name)) {
			Some(LibraryType::Class(id)) => library.part(id - library.id() - 1).unwrap(),
			_ => panic!("{name} is not a class"),
		}
	}

	#[track_caller]
	fn symbol(module: &Module<'static>, name: &str) -> Symbol<'static> {
		module.symbols[&Name(name)].symbol
	}

	#[track_caller]
	fn callable<'m>(module: &'m Module<'static>, name: &str) -> &'m Callable<'static> {
		match symbol(module, name) {
			Symbol::Procedure(id) => &module.callables[id.index],
			_ => panic!("{name} is not a procedure"),
		}
	}

	#[test]
	fn missing_information_is_not_certain() {
		let library = read("Class A\nFunction B(C, ByVal D, ByRef E)\nEnd Class");
		assert!(!library.is_closed());
		assert!(!library.whole().is_complete);
		let class = class(library, "A");
		assert!(!class.is_complete && !class.is_creatable);
		let function = callable(class, "B");
		assert_eq!(function.result.ty, Type::Unknown);
		let by_value: Vec<_> = function.parameters.iter().map(|one| one.by_value).collect();
		assert_eq!(by_value, [None, Some(true), Some(false)]);
		assert_eq!(function.parameters[0].shape.ty, Type::Unknown);
	}

	#[test]
	fn attributes() {
		let library = read(
			"Attribute VB_Name = \"L\"\nAttribute Lib_Closed = True\nClass A\n\
			 Attribute Lib_Closed = True\nAttribute VB_Creatable = True\n\
			 Attribute VB_PredeclaredId = True\nAttribute VB_GlobalNameSpace = True\n\
			 Property Get B()\nAttribute B.VB_UserMemId = 0\nSub C()\n\
			 Attribute C.VB_MemberFlags = \"41\"\nSub D()\n\
			 Attribute D.VB_MemberFlags = \"40\"\nEnd Class\nClass E\nEnd Class",
		);
		assert!(library.is_named(Name("l")) && library.is_closed());
		let class_a = class(library, "A");
		assert!(class_a.is_complete && class_a.is_creatable);
		assert!(matches!(class_a.default_member, Some(Symbol::Property(_))));
		assert!(matches!(symbol(class_a, "C"), Symbol::Ambiguous));
		assert!(matches!(symbol(class_a, "D"), Symbol::Procedure(_)));
		let whole = library.whole();
		assert!(matches!(symbol(whole, "B"), Symbol::Property(_)));
		assert!(matches!(symbol(whole, "A"), Symbol::Variable(_)));
		assert!(whole.default_member.is_none());
		assert!(!class(library, "E").is_complete);
	}

	#[test]
	fn aliases() {
		let library = read(
			"Alias A As B\nAlias B As C\nClass C\nEnd Class\nAlias D As Long\nAlias E As F\n\
			 Enum F\nG\nEnd Enum\nAlias H As I\nAlias I As H\nAlias J As Missing",
		);
		assert_eq!(class(library, "A").name, Some(Name("C")));
		let find = |name| library.find_type(Name(name));
		assert!(matches!(find("D"), Some(LibraryType::Simple(Name("Long")))));
		assert!(matches!(find("E"), Some(LibraryType::Enum(_))));
		assert!(matches!(find("H"), Some(LibraryType::Unknown)));
		assert!(matches!(find("J"), Some(LibraryType::Unknown)));
		assert!(find("K").is_none());
	}

	#[test]
	fn members_of_a_module() {
		let library = read(
			"Module A\nFunction Left$(B)\nFunction Mid$(B)\nFunction Mid(B, C) As Long\n\
			 Const D = 1\nPublic E As Long\nPublic ReadOnly F\n#If Win64 Then\nSub G()\n#Else\n\
			 Sub H()\n#End If\nEnd Module",
		);
		let whole = library.whole();
		assert_eq!(callable(whole, "Left$").parameters.len(), 1);
		// Without a `Left`, it is the same function
		assert_eq!(callable(whole, "Left").parameters.len(), 1);
		assert_eq!(callable(whole, "Mid").parameters.len(), 2);
		assert!(matches!(symbol(whole, "D"), Symbol::Constant));
		let property = |name| match symbol(whole, name) {
			Symbol::Property(property) => property,
			_ => panic!("{name} is not a property"),
		};
		assert!(property("E").read.is_some() && property("E").set_value.is_some());
		assert!(property("F").read.is_some() && property("F").let_value.is_none());
		assert!(whole.symbols.contains_key(&Name("G")));
		assert!(!whole.symbols.contains_key(&Name("H")));
		assert!(library.module_named(Name("a")).is_some());
	}

	/// The files of `data` have no mistakes, and no types that are missing.
	#[test]
	fn files() {
		for library in &LIBRARIES {
			let library: &'static Library = library;
			let name = library.name.0;
			assert_eq!(library.tree.errors(), &[], "{name}");
			assert!(library.is_closed(), "{name}");
			let (reader, tree) = (library.reader(library.id()), &library.tree);
			let statements = tree.statements().iter();
			let mut nodes: Vec<_> = statements.map(|statement| statement.node).collect();
			while let Some(node) = nodes.pop() {
				nodes.extend(tree.children(node));
				if tree.node(node).kind != NodeKind::AsClause {
					continue;
				}
				let ty = reader.type_of_clause(node);
				let is_known = match ty {
					// The objects of the VBA editor. Its library is not included
					Type::Qualified {
						first: Name("VBIDE"),
						..
					} => true,
					Type::Named(_) | Type::Qualified { .. } => library.named(ty).is_ok(),
					_ => true,
				};
				assert!(is_known, "{} in {name}", tree.text(node, library.code));
			}
		}
	}
}
