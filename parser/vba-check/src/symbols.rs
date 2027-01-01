//! What a module declares.

use std::collections::{HashMap, HashSet};

use vba_syntax::{NodeId, NodeKind, SyntaxTree};

use crate::ModuleKind;
use crate::name::Name;

/// The position of a module in its project.
pub(crate) type ModuleId = usize;

/// The type of a variable, a parameter or the value of a function.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub(crate) enum Type<'a> {
	/// There is no type in the code, and the module has a line such as `DefInt A-Z`.
	Unknown,
	Variant,
	/// `Any`, for a parameter of `Declare`.
	Any,
	Object,
	/// The other types of the language, such as `Long` and `String`.
	Simple(Name<'a>),
	/// A name without a point: a type of this module or of another one, or a class.
	Named(Name<'a>),
	/// `Excel.Range`, or the last two names if there are more.
	Qualified {
		first: Name<'a>,
		last: Name<'a>,
		/// Whether there are more names before these two.
		has_more: bool,
	},
	/// The class, document or form that a module of the project describes.
	Module(ModuleId),
}

impl<'a> Type<'a> {
	/// The name in the code, without the one of its library.
	pub(crate) fn last_name(self) -> Option<Name<'a>> {
		match self {
			Type::Named(name) | Type::Qualified { last: name, .. } => Some(name),
			_ => None,
		}
	}
}

#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub(crate) enum Array {
	/// Not an array.
	No,
	/// `a()`
	Dynamic,
	/// `a(1, 2)`, with the number of dimensions.
	Fixed(usize),
	/// `ParamArray a()`, whose size cannot change.
	List,
}

/// What is known about a value: a variable, a parameter or the result of a function.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub(crate) struct Shape<'a> {
	pub(crate) ty: Type<'a>,
	/// The module where the type is written, since its name can mean something else in another one.
	pub(crate) home: ModuleId,
	pub(crate) array: Array,
}

#[derive(Clone, Copy, Debug)]
pub(crate) struct Parameter<'a> {
	/// The node of its name.
	pub(crate) name_node: NodeId,
	pub(crate) name: Name<'a>,
	pub(crate) shape: Shape<'a>,
	pub(crate) is_optional: bool,
	/// `ParamArray`
	pub(crate) is_list: bool,
	/// `ByVal`. Only a library can leave it out without meaning `ByRef`: then it is not known.
	pub(crate) by_value: Option<bool>,
}

#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub(crate) enum CallableKind {
	Sub,
	Function,
	PropertyGet,
	PropertyLet,
	PropertySet,
	Event,
}

impl CallableKind {
	/// How it starts in the code.
	pub(crate) fn words(self) -> &'static str {
		match self {
			CallableKind::Sub => "Sub",
			CallableKind::Function => "Function",
			CallableKind::PropertyGet => "Property Get",
			CallableKind::PropertyLet => "Property Let",
			CallableKind::PropertySet => "Property Set",
			CallableKind::Event => "Event",
		}
	}
}

/// A procedure, a `Declare` or an event.
#[derive(Clone, Debug)]
pub(crate) struct Callable<'a> {
	pub(crate) kind: CallableKind,
	/// The whole line.
	pub(crate) node: NodeId,
	/// The node of its name.
	pub(crate) name_node: NodeId,
	pub(crate) parameters: Vec<Parameter<'a>>,
	/// Whether it starts with `Private`.
	pub(crate) is_private: bool,
	/// Whether it starts with `Friend`.
	pub(crate) is_friend: bool,
	/// Whether it is a `Declare`.
	pub(crate) is_declare: bool,
	/// The value it gives, for a function or `Property Get`.
	pub(crate) result: Shape<'a>,
}

/// The place of a [`Callable`].
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub(crate) struct CallableId {
	pub(crate) home: ModuleId,
	/// The position in [`Module::callables`].
	pub(crate) index: usize,
}

/// What a name means in a module or a procedure.
#[derive(Clone, Copy, Debug)]
pub(crate) enum Symbol<'a> {
	Variable(Shape<'a>),
	/// `Const` or a member of an `Enum`.
	Constant,
	/// A member of several `Enum`, so it needs the name of one before it.
	SharedMember,
	/// Not a property.
	Procedure(CallableId),
	Property(Property),
	/// It is declared more than once, so nothing is certain.
	Ambiguous,
}

impl Symbol<'_> {
	/// Whether it can be in a constant value. It is not certain for a name with several meanings.
	pub(crate) fn is_constant(&self) -> bool {
		!matches!(
			self,
			Symbol::Variable(_) | Symbol::Procedure(_) | Symbol::Property(_)
		)
	}
}

/// A symbol and its declaration.
#[derive(Clone, Copy, Debug)]
pub(crate) struct Entry<'a> {
	pub(crate) symbol: Symbol<'a>,
	/// The position of its name.
	pub(crate) start: u32,
	/// Whether other modules can use it. A member of an `Enum` never belongs to its module.
	pub(crate) is_public: bool,
}

/// The parts of a property.
#[derive(Clone, Copy, Debug, Default)]
pub(crate) struct Property {
	pub(crate) read: Option<CallableId>,
	pub(crate) let_value: Option<CallableId>,
	pub(crate) set_value: Option<CallableId>,
}

/// What `Type` or `Enum` declares.
#[derive(Clone, Debug)]
pub(crate) enum Definition<'a> {
	/// `Type`, with its members.
	Record(HashMap<Name<'a>, Shape<'a>>),
	/// `Enum`, with its members.
	Enum(HashSet<Name<'a>>),
}

/// A `Type` or an `Enum`.
#[derive(Clone, Debug)]
pub(crate) struct TypeEntry<'a> {
	pub(crate) definition: Definition<'a>,
	pub(crate) name_node: NodeId,
	/// The position of its name.
	pub(crate) start: u32,
	pub(crate) is_public: bool,
}

/// The names that a module declares.
#[derive(Debug)]
pub(crate) struct Module<'a> {
	pub(crate) name: Option<Name<'a>>,
	pub(crate) kind: ModuleKind,
	/// Whether all the declarations were read. If one has a mistake, a name may only seem to be
	/// missing.
	pub(crate) is_complete: bool,
	/// Whether it has `Option Explicit`.
	pub(crate) is_explicit: bool,
	/// Whether its name is also an object, as for a document or a form.
	pub(crate) has_instance: bool,
	/// The lines with `Implements`: the node of the type, and the type.
	pub(crate) interfaces: Vec<(NodeId, Type<'a>)>,
	/// The variables with `WithEvents`.
	pub(crate) event_variables: Vec<(NodeId, Shape<'a>)>,
	pub(crate) symbols: HashMap<Name<'a>, Entry<'a>>,
	pub(crate) types: HashMap<Name<'a>, TypeEntry<'a>>,
	pub(crate) events: HashMap<Name<'a>, CallableId>,
	pub(crate) callables: Vec<Callable<'a>>,
	/// Whether `New` can create an object of this class. Only known for libraries.
	pub(crate) is_creatable: bool,
	/// What `a(1)` or `a = 1` uses when `a` is an object of this class. Only known for libraries.
	pub(crate) default_member: Option<Symbol<'a>>,
}

impl Module<'_> {
	/// Whether what is not declared here cannot come from somewhere else. A document or a form also
	/// has the members of its library, such as `Range` in a sheet.
	pub(crate) fn has_only_declared(&self) -> bool {
		self.is_complete && matches!(self.kind, ModuleKind::Standard | ModuleKind::Class)
	}
}

/// Reads the declarations of a module.
#[derive(Clone, Copy)]
pub(crate) struct Reader<'a> {
	pub(crate) code: &'a str,
	pub(crate) tree: &'a SyntaxTree,
	/// The type when the code has none.
	pub(crate) default_type: Type<'a>,
	/// The first index of an array without `To`, from `Option Base`.
	pub(crate) lowest_index: i64,
	/// The module that it reads.
	pub(crate) home: ModuleId,
	/// Whether the code is a declaration file.
	pub(crate) is_library: bool,
}

impl<'a> Reader<'a> {
	pub(crate) fn name(&self, id: NodeId) -> Name<'a> {
		Name(self.tree.name(id, self.code))
	}

	pub(crate) fn child(&self, id: NodeId, kind: NodeKind) -> Option<NodeId> {
		self.tree.child(id, kind)
	}

	/// The words before the name of a declaration, such as `Public` or `ByVal`.
	pub(crate) fn has_word(&self, id: NodeId, name: NodeId, word: &str) -> bool {
		let (start, end) = (self.tree.node(id).start, self.tree.node(name).start);
		self.code[start as usize..end as usize]
			.split_ascii_whitespace()
			.any(|other| other.eq_ignore_ascii_case(word))
	}

	/// The type and the bounds of a declaration.
	pub(crate) fn shape(&self, id: NodeId, name: NodeId) -> Shape<'a> {
		let clause = self.child(id, NodeKind::AsClause);
		let mut array = match self.child(id, NodeKind::ArrayBounds) {
			Some(bounds) => match self.tree.children(bounds).count() {
				0 => Array::Dynamic,
				count => Array::Fixed(count),
			},
			None => Array::No,
		};
		let ty = match clause {
			Some(clause) => {
				// The value of a function can be an array, as in `As Long()`
				if self.tree.text(clause, self.code).ends_with(')') {
					array = Array::Dynamic;
				}
				self.type_of_clause(clause)
			}
			None => self.type_of_suffix(name).unwrap_or(self.default_type),
		};
		Shape {
			ty,
			home: self.home,
			array,
		}
	}

	/// The type after `As`.
	pub(crate) fn type_of_clause(&self, clause: NodeId) -> Type<'a> {
		self.child(clause, NodeKind::TypeName)
			.map_or(Type::Unknown, |id| self.type_name(id))
	}

	pub(crate) fn type_name(&self, id: NodeId) -> Type<'a> {
		let mut names = self.tree.children(id);
		if let Some(mut first) = names.next() {
			let mut last = names.next();
			let mut has_more = false;
			for name in names {
				first = last.replace(name).unwrap_or(first);
				has_more = true;
			}
			return match last {
				Some(last) => Type::Qualified {
					first: self.name(first),
					last: self.name(last),
					has_more,
				},
				// The editor does not see it as a word of the language
				None if self.name(first) == Name("Object") => Type::Object,
				None => Type::Named(self.name(first)),
			};
		}
		let name = Name(self.tree.text(id, self.code));
		if name == Name("Variant") {
			Type::Variant
		} else if name == Name("Object") {
			Type::Object
		} else if name == Name("Any") {
			Type::Any
		} else {
			Type::Simple(name)
		}
	}

	fn type_of_suffix(&self, name: NodeId) -> Option<Type<'a>> {
		let text = self.tree.text(name, self.code);
		let ty = match text.as_bytes().last()? {
			_ if text.starts_with('[') => return None,
			b'%' => "Integer",
			b'&' => "Long",
			b'^' => "LongLong",
			b'!' => "Single",
			b'#' => "Double",
			b'@' => "Currency",
			b'$' => "String",
			_ => return None,
		};
		Some(Type::Simple(Name(ty)))
	}

	/// A procedure, a `Declare` or an event. There is none if its name is missing.
	pub(crate) fn callable(&self, id: NodeId, kind: CallableKind) -> Option<Callable<'a>> {
		let name_node = self.child(id, NodeKind::Name)?;
		let list = self.child(id, NodeKind::ParameterList);
		let parameters = list.map_or_else(Vec::new, |list| {
			let nodes = self.tree.children(list);
			nodes.filter_map(|node| self.parameter(node)).collect()
		});
		Some(Callable {
			kind,
			node: id,
			name_node,
			parameters,
			is_private: self.has_word(id, name_node, "Private"),
			is_friend: self.has_word(id, name_node, "Friend"),
			is_declare: self.tree.node(id).kind == NodeKind::DeclareStatement,
			result: self.shape(id, name_node),
		})
	}

	fn parameter(&self, node: NodeId) -> Option<Parameter<'a>> {
		let name_node = self.child(node, NodeKind::Name)?;
		let has = |word| self.has_word(node, name_node, word);
		let mut shape = self.shape(node, name_node);
		if has("ParamArray") {
			shape.array = Array::List;
		}
		Some(Parameter {
			name_node,
			name: self.name(name_node),
			shape,
			is_optional: has("Optional"),
			is_list: has("ParamArray"),
			by_value: match has("ByVal") {
				false if self.is_library && !has("ByRef") => None,
				by_value => Some(by_value),
			},
		})
	}
}
