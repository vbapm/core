//! The names that the modules of a project share.

use std::collections::HashSet;
use std::collections::hash_map::{Entry as MapEntry, HashMap};

use crate::library::{self, Library, LibraryType};
use crate::name::Name;
use crate::symbols::{
	Callable, CallableId, Definition, Entry, Module, ModuleId, Reader, Shape, Symbol, Type,
	TypeEntry,
};
use crate::{ModuleKind, Surroundings};

/// What a type is, once its name has been looked up.
#[derive(Clone, Copy, Debug)]
pub(crate) enum Target<'p, 'a> {
	Variant,
	Object,
	Simple(Name<'a>),
	Record(ModuleId, &'p TypeEntry<'a>),
	Enum(&'p TypeEntry<'a>),
	/// The class, document or form of this module.
	Module(ModuleId),
	/// Not a type, but the name of a module of procedures.
	Procedures,
	/// Several modules have a public type with this name.
	Several,
	/// A module of the project does not have this type.
	Missing,
	/// It can come from a library.
	Unknown,
}

/// What matters about a type, to know what can be done with a value.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub(crate) enum Class {
	Variant,
	Object,
	Simple,
	Record,
	Enum,
	/// A type of a library, or that is not known.
	Other,
}

/// What a public name means in the other modules.
#[derive(Clone, Copy, Debug)]
pub(crate) enum Global<'a> {
	One(Entry<'a>),
	/// The name of a `Type` or an `Enum`, which is not a value.
	Type,
	/// It is in several modules, so it needs the name of one before it.
	Several,
}

#[derive(Debug)]
pub(crate) struct Project<'a> {
	modules: Vec<Module<'a>>,
	by_name: HashMap<Name<'a>, ModuleId>,
	globals: HashMap<Name<'a>, Global<'a>>,
	/// The public types, unless several modules have one with the same name.
	types: HashMap<Name<'a>, Option<ModuleId>>,
	/// The names of the public `Enum`, and whether another one or a module has the same.
	enums: HashMap<Name<'a>, bool>,
	/// The libraries that are known, in the order where a name is looked for.
	libraries: Vec<&'static Library>,
	/// How many of them, from the first one, can be searched for a name alone. The names of the other
	/// ones can be hidden by a module or a library that is missing.
	visible: usize,
	/// Whether a name that is not found does not exist. Otherwise it can be in a library that is not
	/// known, or in a module that is missing.
	knows_all: bool,
	/// The name of the project, if it is known.
	own_name: Option<Name<'a>>,
}

impl<'a> Project<'a> {
	/// The readers are for the modules in the same position.
	pub(crate) fn new(
		modules: Vec<Module<'a>>,
		readers: &[Reader<'a>],
		surroundings: &Surroundings<'a>,
	) -> Self {
		let names = surroundings.libraries.iter();
		let found: Vec<_> = names.map(|name| library::library(name)).collect();
		let knows_modules =
			surroundings.has_all_modules && modules.iter().all(|module| module.is_complete);
		let is_closed = |library: &Option<&Library>| library.is_some_and(Library::is_closed);
		let visible = match found.iter().position(|library| !is_closed(library)) {
			_ if !knows_modules => 0,
			// The names that it has are certain, but not the ones of the next library
			Some(first) => first + usize::from(found[first].is_some()),
			None => found.len(),
		};
		let mut project = Project {
			knows_all: knows_modules && found.iter().all(is_closed),
			own_name: surroundings.project_name.map(Name),
			libraries: found.into_iter().flatten().collect(),
			visible,
			by_name: HashMap::new(),
			globals: HashMap::new(),
			types: HashMap::new(),
			enums: HashMap::new(),
			modules,
		};
		for (id, module) in project.modules.iter().enumerate() {
			if let Some(name) = module.name {
				project.by_name.entry(name).or_insert(id);
			}
		}
		for (id, module) in project.modules.iter().enumerate() {
			let is_standard = module.kind == ModuleKind::Standard;
			for (&name, entry) in &module.symbols {
				// The members of an `Enum` are public in all the modules
				let is_constant = matches!(entry.symbol, Symbol::Constant | Symbol::SharedMember);
				if !entry.is_public || !(is_standard || is_constant) {
					continue;
				}
				match project.globals.entry(name) {
					MapEntry::Vacant(place) => {
						place.insert(Global::One(*entry));
					}
					MapEntry::Occupied(mut place) => {
						let is_same = match place.get() {
							Global::One(other) => {
								is_same_declare(&project.modules, readers, *other, *entry)
							}
							_ => false,
						};
						if !is_same {
							place.insert(Global::Several);
						}
					}
				}
			}
			for (&name, entry) in &module.types {
				let is_enum = matches!(entry.definition, Definition::Enum(_));
				if !entry.is_public || !(is_standard || is_enum) {
					continue;
				}
				project
					.types
					.entry(name)
					.and_modify(|known| *known = None)
					.or_insert(Some(id));
				if is_enum {
					let has_module = project.by_name.contains_key(&name);
					project
						.enums
						.entry(name)
						.and_modify(|is_twice| *is_twice = true)
						.or_insert(has_module);
				}
				// A type and a value of the same module can have the same name
				let own = module.symbols.get(&name);
				if own.is_none_or(|own| !own.is_public) {
					project
						.globals
						.entry(name)
						.and_modify(|known| *known = Global::Several)
						.or_insert(Global::Type);
				}
			}
		}
		project
	}

	/// A module of the project, or a class of a library.
	pub(crate) fn at(&self, id: ModuleId) -> &Module<'a> {
		match library::module(id) {
			Some(module) => module,
			None => &self.modules[id],
		}
	}

	pub(crate) fn callable(&self, id: CallableId) -> &Callable<'a> {
		&self.at(id.home).callables[id.index]
	}

	pub(crate) fn knows_all(&self) -> bool {
		self.knows_all
	}

	pub(crate) fn own_name(&self) -> Option<Name<'a>> {
		self.own_name
	}

	/// The libraries where a name alone is looked for.
	fn visible(&self) -> impl Iterator<Item = &'static Library> {
		self.libraries[..self.visible].iter().copied()
	}

	/// Whether a library can have this name before one of its own.
	pub(crate) fn is_in_libraries(&self, name: Name) -> bool {
		self.libraries.iter().any(|library| {
			library.is_named(name)
				|| library.module_named(name).is_some()
				|| library.find_type(name).is_some()
		})
	}

	/// What a name means in the libraries, when the project does not declare it.
	pub(crate) fn find_in_libraries(&self, name: Name) -> Option<Entry<'static>> {
		self.visible().find_map(|library| {
			let symbols: &'static HashMap<Name, Entry> = &library.whole().symbols;
			symbols.get(&name).copied()
		})
	}

	/// A library, or one of its modules of functions, such as `Strings`.
	pub(crate) fn library_module(&self, name: Name) -> Option<ModuleId> {
		let mut libraries = self.libraries.iter();
		let whole = libraries.find(|library| library.is_named(name));
		whole.map(|library| library.id()).or_else(|| {
			self.visible()
				.find_map(|library| library.module_named(name))
		})
	}

	pub(crate) fn library_type(&self, name: Name) -> Option<LibraryType> {
		self.visible().find_map(|library| library.find_type(name))
	}

	pub(crate) fn module(&self, name: Name<'a>) -> Option<ModuleId> {
		self.by_name.get(&name).copied()
	}

	pub(crate) fn global(&self, name: Name<'a>) -> Option<Global<'a>> {
		self.globals.get(&name).copied()
	}

	/// Whether the name of a public `Enum` is not unique, which is never allowed.
	pub(crate) fn is_repeated_enum(&self, name: Name<'a>) -> bool {
		self.enums.get(&name) == Some(&true)
	}

	/// What a type means in a module.
	pub(crate) fn resolve(&self, ty: Type<'a>, home: ModuleId) -> Target<'_, 'a> {
		match ty {
			Type::Variant => Target::Variant,
			Type::Object => Target::Object,
			Type::Simple(name) => Target::Simple(name),
			Type::Module(id) => Target::Module(id),
			Type::Unknown | Type::Any => Target::Unknown,
			Type::Named(name) => {
				let module = &self.modules[home];
				if let Some(entry) = module.types.get(&name) {
					return target(home, entry);
				}
				// Its own type can be in a line with a mistake
				if !module.is_complete {
					return Target::Unknown;
				}
				if let Some(id) = self.module(name) {
					return match self.modules[id].kind {
						ModuleKind::Standard => Target::Procedures,
						_ => Target::Module(id),
					};
				}
				match self.types.get(&name) {
					Some(Some(id)) => target(*id, &self.modules[*id].types[&name]),
					Some(None) => Target::Several,
					None => match self.library_type(name) {
						Some(found) => library_target(found),
						None if self.knows_all => Target::Missing,
						None => Target::Unknown,
					},
				}
			}
			Type::Qualified {
				first,
				last,
				has_more,
			} => {
				if has_more {
					return Target::Unknown;
				}
				let Some(id) = self.module(first) else {
					let mut libraries = self.libraries.iter();
					return match libraries.find(|library| library.is_named(first)) {
						Some(library) => library
							.find_type(last)
							.map_or(Target::Missing, library_target),
						// It can have the name of the project before it
						None if self.knows_all && self.own_name.is_some_and(|own| own != first) => {
							Target::Missing
						}
						None => Target::Unknown,
					};
				};
				let module = &self.modules[id];
				let entry = module.types.get(&last);
				match entry.map(|entry| (&entry.definition, entry.is_public, entry)) {
					// An `Enum` cannot have the name of its module before it
					Some((Definition::Record(_), is_public, entry)) if is_public || id == home => {
						Target::Record(id, entry)
					}
					None if !module.is_complete => Target::Unknown,
					_ => Target::Missing,
				}
			}
		}
	}

	pub(crate) fn class(&self, shape: Shape<'a>) -> Class {
		match self.resolve(shape.ty, shape.home) {
			Target::Variant => Class::Variant,
			Target::Object | Target::Module(_) => Class::Object,
			Target::Simple(_) => Class::Simple,
			Target::Record(..) => Class::Record,
			Target::Enum(..) => Class::Enum,
			Target::Procedures | Target::Several | Target::Missing | Target::Unknown => {
				Class::Other
			}
		}
	}

	/// Whether two declarations have the same type. If it is not certain, they do.
	pub(crate) fn is_same_type(&self, left: Shape<'a>, right: Shape<'a>) -> bool {
		let find = |shape: Shape<'a>| match self.resolve(shape.ty, shape.home) {
			// The editor sees a member of `Enum` as a `Long`
			Target::Enum(..) => Target::Simple(Name("Long")),
			target => target,
		};
		let is_long = |name| name == Name("Long") || name == Name("LongLong");
		match (find(left), find(right)) {
			(Target::Several | Target::Missing | Target::Procedures, _)
			| (_, Target::Several | Target::Missing | Target::Procedures) => true,
			(Target::Variant, Target::Variant) | (Target::Object, Target::Object) => true,
			(Target::Module(left), Target::Module(right)) => left == right,
			(Target::Record(left, one), Target::Record(right, other)) => {
				left == right && one.start == other.start
			}
			(Target::Simple(left), Target::Simple(right)) => {
				let pointer = Name("LongPtr");
				left == right
					|| (left == pointer && is_long(right))
					|| (right == pointer && is_long(left))
			}
			(Target::Unknown, other) => self.can_be(left, other, right),
			(other, Target::Unknown) => self.can_be(right, other, left),
			_ => false,
		}
	}

	/// Whether a type that was not found can be the same as another one.
	fn can_be(&self, unknown: Shape<'a>, other: Target<'_, 'a>, shape: Shape<'a>) -> bool {
		let Some(name) = unknown.ty.last_name() else {
			return true;
		};
		if !self.modules[unknown.home].is_complete {
			return true;
		}
		match other {
			// It can be an `Enum` of a library
			Target::Simple(simple) => simple == Name("Long"),
			_ => shape.ty.last_name() == Some(name),
		}
	}

	pub(crate) fn is_same_shape(&self, left: Shape<'a>, right: Shape<'a>) -> bool {
		left.array == right.array && self.is_same_type(left, right)
	}

	/// The members of the `Enum` that has this name in a module.
	pub(crate) fn enum_members(
		&self,
		name: Name<'a>,
		home: ModuleId,
	) -> Option<&HashSet<Name<'a>>> {
		match self.resolve(Type::Named(name), home) {
			Target::Enum(entry) => match &entry.definition {
				Definition::Enum(members) => Some(members),
				Definition::Record(_) => None,
			},
			_ => None,
		}
	}
}

fn library_target<'p, 'a>(found: LibraryType) -> Target<'p, 'a> {
	match found {
		LibraryType::Class(id) => Target::Module(id),
		LibraryType::Enum(entry) => Target::Enum(entry),
		LibraryType::Simple(name) => Target::Simple(name),
		LibraryType::Unknown => Target::Unknown,
	}
}

fn target<'p, 'a>(home: ModuleId, entry: &'p TypeEntry<'a>) -> Target<'p, 'a> {
	match entry.definition {
		Definition::Record(_) => Target::Record(home, entry),
		Definition::Enum(_) => Target::Enum(entry),
	}
}

/// Several modules can have the same `Declare`, if everything in it is the same.
fn is_same_declare(modules: &[Module], readers: &[Reader], left: Entry, right: Entry) -> bool {
	let (Symbol::Procedure(left), Symbol::Procedure(right)) = (left.symbol, right.symbol) else {
		return false;
	};
	let words = |id: CallableId| {
		let callable = &modules[id.home].callables[id.index];
		callable.is_declare.then(|| {
			let reader = &readers[id.home];
			let text = reader.tree.text(callable.node, reader.code);
			let words = text.split(|letter: char| letter.is_whitespace() || letter == '_');
			words.filter(|word| !word.is_empty() && !word.eq_ignore_ascii_case("Public"))
		})
	};
	match (words(left), words(right)) {
		(Some(mut left), Some(mut right)) => loop {
			match (left.next(), right.next()) {
				(None, None) => return true,
				(Some(left), Some(right)) if left.eq_ignore_ascii_case(right) => {}
				_ => return false,
			}
		},
		_ => false,
	}
}
