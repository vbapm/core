use vba_syntax::SyntaxTree;

/// A mistake that prevents the module from compiling.
#[derive(Clone, Debug, PartialEq, Eq)]
pub struct Problem {
	/// What is wrong.
	pub kind: ProblemKind,
	/// Position of the first byte of the text with the mistake.
	pub start: u32,
	/// Position after the last byte.
	pub end: u32,
	/// Something that is not in the text, such as the name of a missing procedure.
	pub detail: Option<String>,
}

macro_rules! problems {
	($($(#[$doc:meta])* $kind:ident $name:literal $message:literal,)*) => {
		/// What is wrong in the code.
		#[derive(Clone, Copy, Debug, PartialEq, Eq, Hash)]
		#[non_exhaustive]
		pub enum ProblemKind {
			$($(#[$doc])* $kind,)*
		}

		impl ProblemKind {
			/// All the kinds.
			pub const ALL: &[ProblemKind] = &[$(ProblemKind::$kind,)*];

			/// The name of the kind outside Rust. It does not change between versions, so files
			/// can refer to it.
			pub const fn name(self) -> &'static str {
				match self {
					$(ProblemKind::$kind => $name,)*
				}
			}

			/// `{}` is the text with the mistake, and `{+}` the detail.
			const fn message(self) -> &'static str {
				match self {
					$(ProblemKind::$kind => $message,)*
				}
			}
		}
	};
}

problems! {
	/// Two declarations of the same name in the same place.
	DuplicateName "duplicate-name" "`{}` is already declared",
	/// A member of several `Enum`, without the name of one of them.
	AmbiguousName "ambiguous-name" "Several `Enum` have a member `{}`, so write the name of one before it",
	/// Several modules have a public declaration with the same name, and it is used without the name
	/// of one of them.
	AmbiguousInProject "ambiguous-in-project" "Several modules have a public `{}`, so write the name of one before it",
	/// A name is used above its declaration.
	UsedBeforeDeclaration "used-before-declaration" "`{}` is used before its declaration",
	/// A name that is not declared, in a module with `Option Explicit` or where a constant is needed.
	UndeclaredName "undeclared-name" "`{}` is not declared",
	/// A call of something that does not exist.
	UndeclaredProcedure "undeclared-procedure" "There is no procedure or array named `{}`",
	/// Two labels or line numbers with the same name in a procedure.
	DuplicateLabel "duplicate-label" "The label `{}` is already in this procedure",
	/// A label that is not in the procedure.
	MissingLabel "missing-label" "The label `{}` is not in this procedure",
	/// A new value for a constant or a member of an `Enum`.
	ConstantChanged "constant-changed" "`{}` is a constant, so its value cannot change",
	/// A variable or a call where only a constant value is possible.
	ConstantNeeded "constant-needed" "A constant value is needed here",
	/// A new value for a procedure that is not a property.
	ProcedureChanged "procedure-changed" "`{}` is a procedure, so it cannot get a value",
	/// A property without the `Get`, `Let` or `Set` that is needed.
	MissingAccessor "missing-accessor" "The property `{}` does not have the `Get`, `Let` or `Set` that this needs",
	/// Something that is not an array where only an array is possible.
	NotAnArray "not-an-array" "`{}` is not an array",
	/// `ReDim` of an array that has bounds, or of a `ParamArray`.
	FixedArray "fixed-array" "The size of the array `{}` cannot change",
	/// A value for a whole array that has bounds.
	ArrayChanged "array-changed" "`{}` is an array with a fixed size, so only its items can get a value",
	/// `ReDim` with another type than the declaration.
	OtherType "other-type" "`{}` is declared with another type",
	/// More or less indexes than the array has dimensions.
	WrongDimensions "wrong-dimensions" "The array `{}` has another number of dimensions",
	/// The first bound of an array is higher than the last one.
	ReversedBounds "reversed-bounds" "The first bound is higher than the last one",
	/// A value that cannot be an object, where an object is needed.
	NotAnObject "not-an-object" "`{}` is not an object",
	/// `New` with a type that is not a class.
	NotAClass "not-a-class" "`{}` is not a class, so it cannot follow `New`",
	/// A module of procedures where a value or a type is needed.
	ModuleAsValue "module-as-value" "`{}` is a module, so it cannot be a value or a type",
	/// A type that is not in the module before it.
	UnknownType "unknown-type" "There is no type `{}`",
	/// `Implements` with something that a class cannot implement.
	NotAnInterface "not-an-interface" "This class cannot implement `{}`",
	/// A class does not have all the procedures of its interface.
	MissingImplementation "missing-implementation" "This class needs a `{+}` to implement `{}`",
	/// A procedure does not have the parameters or the result of the interface or the event.
	OtherHeader "other-header" "The parameters or the type of `{}` differ from the interface or the event",
	/// A call of something that is not a procedure.
	NotAProcedure "not-a-procedure" "`{}` is not a procedure",
	/// A member of a value that has none.
	NoMembers "without-members" "`{}` has no members",
	/// A name that is not a member of its `Type`, `Enum` or class.
	UnknownMember "unknown-member" "There is no member named `{}`",
	/// `For Each` in something that is not an array or a collection.
	NotEnumerable "not-enumerable" "`For Each` cannot read `{}`",
	/// The variable of a loop has a type that is not allowed.
	WrongLoopVariable "wrong-loop-variable" "`{}` cannot be the variable of this loop, because of its type",
	/// A `Sub` where a value is needed.
	NoValue "no-value" "`{}` is a `Sub`, so it gives no value",
	/// Not all the required arguments are given.
	MissingArgument "missing-argument" "`{}` needs more arguments",
	/// More arguments than the procedure has.
	TooManyArguments "too-many-arguments" "There are too many arguments, starting with `{}`",
	/// The name of an argument that the procedure does not have.
	UnknownArgument "unknown-argument" "There is no parameter named `{}`",
	/// Two values for the same parameter.
	DuplicateArgument "duplicate-argument" "The argument `{}` is given twice",
	/// An argument with a type that cannot become the one of the parameter.
	ArgumentType "argument-type" "The type of `{}` does not work for the parameter `{+}`",
	/// A variable whose type is not exactly the one of the parameter, which the procedure can change.
	ByRefType "by-ref-type" "The parameter `{+}` is `ByRef`, so `{}` must have exactly the same type",
	/// `RaiseEvent` with an event that the module does not declare.
	UnknownEvent "unknown-event" "This module does not declare the event `{}`",
	/// Something that only works in classes, documents and forms.
	OnlyInObjects "only-in-objects" "This is only allowed in the module of a class, a document or a form",
	/// Something that does not work in classes, documents and forms.
	NotInObjects "not-in-objects" "This is not allowed in the module of a class, a document or a form",
	/// Something that cannot be public in classes, documents and forms.
	NotPublic "not-public" "`{}` must be private, because this is the module of a class, a document or a form",
	/// A public declaration with a private `Type` or `Enum`.
	PrivateType "private-type" "`{}` is public, but it uses a private type",
	/// `WithEvents` with a type that has no events.
	NoEvents "no-events" "`WithEvents` needs a class that has events",
	/// The parts of a property don't have the same parameters or type.
	PropertyMismatch "property-mismatch" "The parameters or the type of `{}` differ from the other parts of the property",
	/// A parameter that is a `Type`, with `ByVal` or `Optional`.
	RecordParameter "record-parameter" "`{}` is a `Type`, so it cannot be `ByVal` or `Optional`",
	/// More than 60 parameters.
	TooManyParameters "too-many-parameters" "A procedure can have 60 parameters at most",
	/// The same `Option` twice.
	DuplicateOption "duplicate-option" "This line can only be there once",
}

impl Problem {
	/// What to show to the user. It needs the code that was checked.
	pub fn message(&self, code: &str) -> String {
		let text = code.get(self.start as usize..self.end as usize);
		let message = self.kind.message();
		let message = message.replace("{+}", self.detail.as_deref().unwrap_or_default());
		message.replace("{}", text.unwrap_or_default())
	}

	pub(crate) fn at(kind: ProblemKind, tree: &SyntaxTree, node: vba_syntax::NodeId) -> Self {
		let node = tree.node(node);
		Problem {
			kind,
			start: node.start,
			end: node.end,
			detail: None,
		}
	}
}
