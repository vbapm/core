//! The names of VBA, Excel and the other libraries that a project can use.
//!
//! The files in `data` come from the libraries themselves, see `data/read-libraries.ps1`. A library is
//! read like a module of the project, and its classes too. Since there are many, a class is only read
//! when the code uses it.

use std::collections::HashMap;
use std::sync::{LazyLock, OnceLock};

use vba_syntax::NodeId;

use crate::ModuleKind;
use crate::name::Name;
use crate::symbols::{
	Array, Callable, CallableId, CallableKind, Definition, Entry, Module, ModuleId, Parameter,
	Property, Shape, Symbol, Type, TypeEntry,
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
	LazyLock::new(|| Library::new(0, include_str!("../data/vba.txt"))),
	LazyLock::new(|| Library::new(1, include_str!("../data/excel.txt"))),
	LazyLock::new(|| Library::new(2, include_str!("../data/stdole.txt"))),
	LazyLock::new(|| Library::new(3, include_str!("../data/office.txt"))),
	LazyLock::new(|| Library::new(4, include_str!("../data/msforms.txt"))),
	LazyLock::new(|| Library::new(5, include_str!("../data/scripting.txt"))),
];

const NAMES: [&str; 6] = ["VBA", "Excel", "stdole", "Office", "MSForms", "Scripting"];

/// The modules of a library have higher numbers than the ones of a project.
const FIRST: ModuleId = 1 << 20;

pub(crate) struct Library {
	position: usize,
	name: Name<'static>,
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
	Interface,
	Class,
	Alias,
	/// `Type` and others that say nothing here.
	Other,
}

/// An `Enum`, a class or another part of a library.
struct Part {
	kind: PartKind,
	name: Name<'static>,
	/// The words after the name.
	flags: &'static str,
	/// The lines about its members.
	text: &'static str,
	module: OnceLock<Module<'static>>,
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
	fn new(position: usize, text: &'static str) -> Self {
		let mut parts: Vec<Part> = Vec::new();
		let mut by_name = HashMap::new();
		let (first, mut rest) = text.split_once('\n').unwrap_or((text, ""));
		while let Some((line, after)) = rest.split_once('\n') {
			// The members start with a tab
			let mut end = 0;
			while after[end..].starts_with('\t') {
				end += after[end..]
					.find('\n')
					.map_or(after.len() - end, |at| at + 1);
			}
			let mut words = line.splitn(3, ' ');
			let kind = match words.next() {
				Some("enum") => PartKind::Enum,
				Some("module") => PartKind::Module,
				Some("interface") => PartKind::Interface,
				Some("class") => PartKind::Class,
				Some("alias") => PartKind::Alias,
				_ => PartKind::Other,
			};
			let name = Name(words.next().unwrap_or_default());
			by_name.insert(name, parts.len());
			parts.push(Part {
				kind,
				name,
				flags: words.next().unwrap_or_default(),
				text: &after[..end],
				module: OnceLock::new(),
			});
			rest = &after[end..];
		}
		Library {
			position,
			name: Name(first.split(' ').nth(1).unwrap_or_default()),
			parts,
			by_name,
			whole: OnceLock::new(),
		}
	}

	pub(crate) fn is_named(&self, name: Name) -> bool {
		self.name == name
	}

	/// The number of the library itself, where its global names are.
	pub(crate) fn id(&self) -> ModuleId {
		(self.position + 1) * FIRST
	}

	/// What can be used without the name of a class: functions, constants and types.
	pub(crate) fn whole(&'static self) -> &'static Module<'static> {
		self.whole.get_or_init(|| {
			let mut module = empty(self.name, ModuleKind::Standard, true);
			for part in &self.parts {
				match part.kind {
					PartKind::Enum => {
						let members = part.text.lines().map(|line| Name(line.trim_start()));
						for name in members.clone() {
							module
								.symbols
								.entry(name)
								.or_insert(entry(Symbol::Constant));
						}
						let definition = TypeEntry {
							definition: Definition::Enum(members.collect()),
							name_node: NodeId::default(),
							start: 0,
							is_public: true,
						};
						module.types.insert(part.name, definition);
					}
					PartKind::Module => self.read(part.text, self.id(), &mut module),
					PartKind::Class if part.has("global") => {
						if let Some(members) = self.related(part, "default implements ") {
							self.read(members.text, self.id(), &mut module);
						}
					}
					_ => {}
				}
			}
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
		let mut index = self.index(name)?;
		// `_Worksheet` has the members of `Worksheet`
		let class = name.0.strip_prefix('_').map(Name);
		index = class.and_then(|name| self.index(name)).unwrap_or(index);
		let part = &self.parts[index];
		Some(match part.kind {
			PartKind::Enum => match self.whole().types.get(&part.name) {
				Some(entry) => LibraryType::Enum(entry),
				None => LibraryType::Unknown,
			},
			PartKind::Class | PartKind::Interface => LibraryType::Class(self.id() + index + 1),
			PartKind::Alias => match self.type_of(part.text.trim()) {
				Type::Simple(name) => LibraryType::Simple(name),
				_ => LibraryType::Unknown,
			},
			PartKind::Module => return None,
			PartKind::Other => LibraryType::Unknown,
		})
	}

	/// The interface with the members or the events of a class.
	fn related(&'static self, class: &Part, role: &str) -> Option<&'static Part> {
		let mut lines = class.text.lines();
		let name = lines.find_map(|line| line.trim_start().strip_prefix(role))?;
		self.index(Name(name)).map(|index| &self.parts[index])
	}

	fn part(&'static self, index: usize) -> Option<&'static Module<'static>> {
		let part = self.parts.get(index)?;
		Some(part.module.get_or_init(|| {
			let id = self.id() + index + 1;
			if part.kind == PartKind::Module {
				let mut module = empty(part.name, ModuleKind::Standard, true);
				self.read(part.text, id, &mut module);
				return module;
			}
			let members = match part.kind {
				PartKind::Class => self.related(part, "default implements "),
				_ => Some(part),
			};
			// Excel only refuses a member that is not there if the class says that it has no others
			let is_closed = members.is_some_and(|part| part.has("closed"));
			let mut module = empty(part.name, ModuleKind::Class, is_closed);
			module.is_creatable = part.has("new");
			if let Some(part) = members {
				self.read(part.text, id, &mut module);
			}
			if let Some(events) = self.related(part, "default source ") {
				let mut source = empty(part.name, ModuleKind::Class, true);
				self.read(events.text, id, &mut source);
				// They follow the other ones
				let count = module.callables.len();
				module.callables.extend(source.callables);
				for (name, entry) in source.symbols {
					if let Symbol::Procedure(event) = entry.symbol {
						let index = count + event.index;
						module.events.insert(name, CallableId { home: id, index });
					}
				}
			}
			module
		}))
	}

	/// Adds the members in the lines to a module.
	fn read(&'static self, lines: &'static str, home: ModuleId, module: &mut Module<'static>) {
		for line in lines.lines() {
			let line = line.trim_start();
			// Nothing is certain about a member that code should not use
			if let Some(name) = line.strip_prefix('!') {
				module
					.symbols
					.entry(Name(name))
					.or_insert(entry(Symbol::Ambiguous));
				continue;
			}
			let is_default = line.starts_with('*');
			let mut words = line.trim_start_matches('*').split(' ');
			let (Some(kind), Some(name), Some(ty)) = (words.next(), words.next(), words.next())
			else {
				continue;
			};
			let name = Name(name);
			let result = self.shape(ty, home);
			let parameters: Vec<_> = words.map(|word| self.parameter(word, home)).collect();
			let mut add = |kind, parameters| {
				module.callables.push(Callable {
					kind,
					node: NodeId::default(),
					name_node: NodeId::default(),
					parameters,
					is_private: false,
					is_friend: false,
					is_declare: false,
					result,
				});
				let index = module.callables.len() - 1;
				Some(CallableId { home, index })
			};
			let value = Parameter {
				shape: result,
				..self.parameter(":Variant", home)
			};
			// Excel does not count the arguments of a member that is a variable
			let any = Parameter {
				is_list: true,
				..self.parameter(":Variant", home)
			};
			let mut property = Property::default();
			match kind {
				"const" => {
					module.symbols.insert(name, entry(Symbol::Constant));
					continue;
				}
				"call" => {
					let kind = match ty {
						"-" => CallableKind::Sub,
						_ => CallableKind::Function,
					};
					if let Some(id) = add(kind, parameters) {
						module.symbols.insert(name, entry(Symbol::Procedure(id)));
						if is_default {
							module.default_member = Some(Symbol::Procedure(id));
						}
					}
					continue;
				}
				"get" => property.read = add(CallableKind::PropertyGet, parameters),
				"read" => property.read = add(CallableKind::PropertyGet, vec![any]),
				"let" => property.let_value = add(CallableKind::PropertyLet, parameters),
				"set" => property.set_value = add(CallableKind::PropertySet, parameters),
				"var" => {
					property.read = add(CallableKind::PropertyGet, vec![any]);
					property.let_value = add(CallableKind::PropertyLet, vec![any, value]);
					property.set_value = add(CallableKind::PropertySet, vec![any, value]);
				}
				_ => continue,
			}
			let known = module
				.symbols
				.entry(name)
				.or_insert(entry(Symbol::Property(Property::default())));
			if let Symbol::Property(known) = &mut known.symbol {
				known.read = known.read.or(property.read);
				known.let_value = known.let_value.or(property.let_value);
				known.set_value = known.set_value.or(property.set_value);
				if is_default {
					module.default_member = Some(Symbol::Property(*known));
				}
			}
		}
	}

	/// `?Length:&Variant`, where `?` is for `Optional` and `+` for `ParamArray`.
	fn parameter(&'static self, word: &'static str, home: ModuleId) -> Parameter<'static> {
		let (name, ty) = word.split_once(':').unwrap_or((word, "?"));
		let shape = self.shape(ty, home);
		// `CallByName` has one without `+`
		let is_list = name.starts_with('+') || ty == "&Variant()";
		Parameter {
			name_node: NodeId::default(),
			name: Name(name.trim_start_matches(['?', '+'])),
			shape,
			is_optional: name.starts_with('?'),
			is_list,
			by_value: !ty.starts_with('&'),
		}
	}

	fn shape(&'static self, text: &'static str, home: ModuleId) -> Shape<'static> {
		let text = text.trim_start_matches('&');
		let (text, array) = match text.strip_suffix("()") {
			Some(text) => (text, Array::Dynamic),
			None => (text, Array::No),
		};
		Shape {
			ty: self.type_of(text),
			home,
			array,
		}
	}

	fn type_of(&'static self, text: &'static str) -> Type<'static> {
		let (library, name) = match text.split_once('.') {
			Some((first, name)) => match library(first) {
				Some(library) => (library, name),
				None => return Type::Unknown,
			},
			None => (self, text),
		};
		match name {
			"Variant" => return Type::Variant,
			"Object" => return Type::Object,
			"LONG_PTR" => return Type::Simple(Name("LongPtr")),
			"Boolean" | "Byte" | "Currency" | "Date" | "Double" | "Integer" | "Long"
			| "LongLong" | "Single" | "String"
				if text == name =>
			{
				return Type::Simple(Name(name));
			}
			_ => {}
		}
		match library
			.index(Name(name))
			.map(|index| library.parts[index].kind)
		{
			// Its members are numbers
			Some(PartKind::Enum) => Type::Simple(Name("Long")),
			Some(PartKind::Class | PartKind::Interface | PartKind::Alias) => {
				match library.find_type(Name(name)) {
					Some(LibraryType::Class(id)) => Type::Module(id),
					Some(LibraryType::Simple(name)) => Type::Simple(name),
					_ => Type::Unknown,
				}
			}
			_ => Type::Unknown,
		}
	}
}

impl Part {
	fn has(&self, flag: &str) -> bool {
		self.flags.split(' ').any(|word| word == flag)
	}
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
