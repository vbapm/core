//! What the parser gives back.
//!
//! The statements are a list in the order of the code, and not a tree. Each one knows the block
//! around it. This way, the branches of `#If` can open or close half of a block, such as two
//! versions of a `Sub` line that share one body. The parts of a statement are a tree.

use std::iter;
use std::num::NonZeroU32;

use crate::error::SyntaxError;
use crate::kinds::named_kinds;
use crate::token::Token;

macro_rules! ids {
	($($(#[$doc:meta])* $id:ident,)*) => {
		$(
			$(#[$doc])*
			#[derive(Clone, Copy, Debug, PartialEq, Eq, PartialOrd, Ord, Hash)]
			pub struct $id(NonZeroU32);

			impl $id {
				/// The code is shorter than 4 GB and each byte adds at most one item, so the
				/// number fits.
				pub(crate) fn new(index: usize) -> Self {
					$id(NonZeroU32::MIN.saturating_add(index as u32))
				}

				/// The position in the list.
				pub fn index(self) -> usize {
					self.0.get() as usize - 1
				}
			}
		)*
	};
}

ids! {
	/// Refers to a [`Node`].
	NodeId,
	/// Refers to a [`Statement`].
	StatementId,
	/// Refers to a [`Block`].
	BlockId,
	/// Refers to a [`Branch`].
	BranchId,
}

impl Default for NodeId {
	/// The first node, for what does not come from code.
	fn default() -> Self {
		NodeId::new(0)
	}
}

/// A part of a statement, or a whole statement.
#[derive(Clone, Copy, Debug)]
pub struct Node {
	/// What it is.
	pub kind: NodeKind,
	/// Position of the first byte.
	pub start: u32,
	/// Position after the last byte.
	pub end: u32,
	pub(crate) first_child: Option<NodeId>,
	pub(crate) next: Option<NodeId>,
}

/// A statement, a label or the line that starts, continues or ends a block.
#[derive(Clone, Copy, Debug)]
pub struct Statement {
	/// Its parts.
	pub node: NodeId,
	/// The block around it. For the lines that continue or end a block, such as `Else` and
	/// `End If`, it is that block.
	pub block: Option<BlockId>,
	/// The branch of `#If` around it.
	pub branch: Option<BranchId>,
}

/// Statements between a line such as `For` and its `Next`. Also procedures.
#[derive(Clone, Copy, Debug)]
pub struct Block {
	/// What it is.
	pub kind: BlockKind,
	/// The block around it.
	pub parent: Option<BlockId>,
	/// The statement that opens it.
	pub start: StatementId,
	/// The statement that closes it. It is missing after a mistake, and for `If` on one line.
	pub end: Option<StatementId>,
	/// When several branches of `#If` open the same block, the one that the code after `#End If`
	/// is in.
	pub same_as: Option<BlockId>,
	pub(crate) procedure: Option<BlockId>,
	/// `Else` was found
	pub(crate) has_else: bool,
	/// `Case` was found, or `Do` has a condition
	pub(crate) has_condition: bool,
}

/// The code between two lines such as `#If` and `#Else`.
#[derive(Clone, Copy, Debug)]
pub struct Branch {
	/// The branch around it.
	pub parent: Option<BranchId>,
	/// The `#If`, `#ElseIf` or `#Else` line.
	pub start: StatementId,
	/// Whether this code is used, with the constants given to the parser.
	pub is_active: bool,
}

named_kinds! {
	/// What a block is.
	BlockKind {
		/// `Sub`
		Sub "sub",
		/// `Function`
		Function "function",
		/// `Property Get`
		PropertyGet "property-get",
		/// `Property Let`
		PropertyLet "property-let",
		/// `Property Set`
		PropertySet "property-set",
		/// `Type`
		Type "type",
		/// `Enum`
		Enum "enum",
		/// `If` with `End If`
		If "if",
		/// `If` on one line, without `End If`
		SingleLineIf "single-line-if",
		/// `Select Case`
		SelectCase "select-case",
		/// `For`
		For "for",
		/// `For Each`
		ForEach "for-each",
		/// `Do`
		Do "do",
		/// `While` with `Wend`
		While "while",
		/// `With`
		With "with",
		/// `Class`, only in declaration files
		Class "class",
		/// `Module`, only in declaration files
		Module "module",
	}
}

impl BlockKind {
	/// Whether it is a procedure.
	pub const fn is_procedure(self) -> bool {
		use BlockKind::*;
		matches!(
			self,
			Sub | Function | PropertyGet | PropertyLet | PropertySet
		)
	}

	/// The words that open it.
	pub const fn keyword(self) -> &'static str {
		use BlockKind::*;
		match self {
			Sub => "Sub",
			Function => "Function",
			PropertyGet => "Property Get",
			PropertyLet => "Property Let",
			PropertySet => "Property Set",
			Type => "Type",
			Enum => "Enum",
			If | SingleLineIf => "If",
			SelectCase => "Select Case",
			For => "For",
			ForEach => "For Each",
			Do => "Do",
			While => "While",
			With => "With",
			Class => "Class",
			Module => "Module",
		}
	}

	/// The words that close it.
	pub const fn end_keyword(self) -> &'static str {
		use BlockKind::*;
		match self {
			Sub => "End Sub",
			Function => "End Function",
			PropertyGet | PropertyLet | PropertySet => "End Property",
			Type => "End Type",
			Enum => "End Enum",
			If | SingleLineIf => "End If",
			SelectCase => "End Select",
			For | ForEach => "Next",
			Do => "Loop",
			While => "Wend",
			With => "End With",
			Class => "End Class",
			Module => "End Module",
		}
	}
}

named_kinds! {
	/// What a node is. The names come from Microsoft's specification of the language (MS-VBAL)
	/// when it has one.
	///
	/// The children are in the order of the code. Parts that are optional are missing when the
	/// code does not have them.
	NodeKind {
		// Statements outside procedures
		/// The lines before the attributes, from `VERSION` to `END`. It has no children.
		ModuleHeader "module-header",
		/// `Attribute`. Children: the names between the points, then the values.
		Attribute "attribute",
		/// `Option Explicit` and the others. Its text tells which one.
		OptionDirective "option-directive",
		/// `DefInt A-Z` and the others.
		DefDirective "def-directive",
		/// `Implements`. Child: the type.
		ImplementsDirective "implements-directive",
		/// `Declare`. Children: the name, the library, the alias, the parameters and the type.
		DeclareStatement "declare-statement",
		/// `Event`. Children: the name and the parameters.
		EventDeclaration "event-declaration",
		/// The first line of `Type`. Child: the name.
		TypeDeclaration "type-declaration",
		/// The first line of `Enum`. Child: the name.
		EnumDeclaration "enum-declaration",
		/// A line in `Type`. Children: the name, the bounds and the type.
		TypeMember "type-member",
		/// A line in `Enum`. Children: the name and the value.
		EnumMember "enum-member",
		/// The first line of `Sub`. Children: the name and the parameters.
		SubDeclaration "sub-declaration",
		/// The first line of `Function`. Children: the name, the parameters and the type.
		FunctionDeclaration "function-declaration",
		/// The first line of `Property Get`. Children: the name, the parameters and the type.
		PropertyGetDeclaration "property-get-declaration",
		/// The first line of `Property Let`. Children: the name and the parameters.
		PropertyLetDeclaration "property-let-declaration",
		/// The first line of `Property Set`. Children: the name and the parameters.
		PropertySetDeclaration "property-set-declaration",

		// Only in declaration files
		/// The first line of `Class`. Child: the name.
		ClassDeclaration "class-declaration",
		/// The first line of `Module`. Child: the name.
		ModuleDeclaration "module-declaration",
		/// `Alias`, another name of a type. Children: the name and the type.
		AliasDeclaration "alias-declaration",
		/// `Public ReadOnly`. Children: the variables.
		ReadOnlyDeclaration "read-only-declaration",

		// Declarations anywhere
		/// `Dim`, `Private`, `Public`, `Global` or `Static`. Children: the variables.
		VariableDeclaration "variable-declaration",
		/// `Const`. Children: the constants.
		ConstDeclaration "const-declaration",

		// Statements
		/// A label, or the number of a line.
		Label "label",
		/// A call, with or without `Call`. Children: what is called and its arguments.
		CallStatement "call-statement",
		/// `a = 1`, with or without `Let`. Children: the target and the value.
		LetStatement "let-statement",
		/// `Set`. Children: the target and the value.
		SetStatement "set-statement",
		/// `LSet`. Children: the target and the value.
		LSetStatement "lset-statement",
		/// `RSet`. Children: the target and the value.
		RSetStatement "rset-statement",
		/// `Mid(a, 1) = "b"`. Children: the target and the value.
		MidStatement "mid-statement",
		/// `If` with `End If`. Child: the condition.
		IfStatement "if-statement",
		/// `If` on one line. Child: the condition.
		SingleLineIfStatement "single-line-if-statement",
		/// `ElseIf`. Child: the condition.
		ElseIfClause "else-if-clause",
		/// `Else`.
		ElseClause "else-clause",
		/// `Select Case`. Child: the expression.
		SelectCaseStatement "select-case-statement",
		/// `Case` with values. Children: expressions, [`NodeKind::Range`] and
		/// [`NodeKind::CaseComparison`].
		CaseClause "case-clause",
		/// `Case Else`.
		CaseElseClause "case-else-clause",
		/// `For`. Children: the variable, the first value, the last value and the step.
		ForStatement "for-statement",
		/// `For Each`. Children: the variable and the collection.
		ForEachStatement "for-each-statement",
		/// `Next`. Children: the variables.
		NextClause "next-clause",
		/// `Do`. Child: [`NodeKind::WhileCondition`] or [`NodeKind::UntilCondition`].
		DoStatement "do-statement",
		/// `Loop`. Child: [`NodeKind::WhileCondition`] or [`NodeKind::UntilCondition`].
		LoopClause "loop-clause",
		/// `While`. Child: the condition.
		WhileStatement "while-statement",
		/// `Wend`.
		WendClause "wend-clause",
		/// `With`. Child: the object.
		WithStatement "with-statement",
		/// `End If`, `End Sub` and the others that start with `End`.
		EndClause "end-clause",
		/// `End` alone.
		EndStatement "end-statement",
		/// `Stop`.
		StopStatement "stop-statement",
		/// `Exit Sub`, `Exit For` and the others.
		ExitStatement "exit-statement",
		/// `GoTo`, also when only the number is written after `Then`. Child: the label.
		GotoStatement "goto-statement",
		/// `GoSub`. Child: the label.
		GosubStatement "gosub-statement",
		/// `Return`.
		ReturnStatement "return-statement",
		/// `On` with `GoTo`. Children: the expression and the labels.
		OnGotoStatement "on-goto-statement",
		/// `On` with `GoSub`. Children: the expression and the labels.
		OnGosubStatement "on-gosub-statement",
		/// `On Error`. Child: the label, unless it is `Resume Next`.
		OnErrorStatement "on-error-statement",
		/// `Resume`. Child: the label, if it has one.
		ResumeStatement "resume-statement",
		/// `Error`. Child: the number.
		ErrorStatement "error-statement",
		/// `RaiseEvent`. Children: the event and its arguments.
		RaiseEventStatement "raise-event-statement",
		/// `ReDim`. Children: [`NodeKind::ReDimVariable`].
		RedimStatement "redim-statement",
		/// `Erase`. Children: the arrays.
		EraseStatement "erase-statement",
		/// `Open`. Children: the path, the modes, the file number and the length.
		OpenStatement "open-statement",
		/// `Close`. Children: the file numbers.
		CloseStatement "close-statement",
		/// `Seek`. Children: the file number and the position.
		SeekStatement "seek-statement",
		/// `Lock`. Children: the file number and the records.
		LockStatement "lock-statement",
		/// `Unlock`. Children: the file number and the records.
		UnlockStatement "unlock-statement",
		/// `Line Input`. Children: the file number and the variable.
		LineInputStatement "line-input-statement",
		/// `Input`. Children: the file number and the variables.
		InputStatement "input-statement",
		/// `Width`. Children: the file number and the width.
		WidthStatement "width-statement",
		/// `Print`. Children: the file number and the [`NodeKind::OutputList`].
		PrintStatement "print-statement",
		/// `Write`. Children: the file number and the [`NodeKind::OutputList`].
		WriteStatement "write-statement",
		/// `Get`. Children: the file number, the record and the variable.
		GetStatement "get-statement",
		/// `Put`. Children: the file number, the record and the value.
		PutStatement "put-statement",
		/// `Name`. Children: the old and the new path.
		NameStatement "name-statement",
		/// Text that the parser does not understand.
		UnknownStatement "unknown-statement",

		// Conditional compilation
		/// `#Const`. Children: the name and the value.
		ConstDirective "const-directive",
		/// `#If`. Child: the condition.
		IfDirective "if-directive",
		/// `#ElseIf`. Child: the condition.
		ElseIfDirective "else-if-directive",
		/// `#Else`.
		ElseDirective "else-directive",
		/// `#End If`.
		EndIfDirective "end-if-directive",

		// Parts of declarations
		/// A name that is declared, or the name of a member after a point.
		Name "name",
		/// A variable. Children: the name, the bounds and the type.
		Variable "variable",
		/// A constant. Children: the name, the type and the value.
		Constant "constant",
		/// The parameters of a procedure, with their parentheses.
		ParameterList "parameter-list",
		/// A parameter. Children: the name, the type and the default value.
		Parameter "parameter",
		/// The bounds of an array, with their parentheses. It is empty in `a()`.
		ArrayBounds "array-bounds",
		/// A variable of `ReDim`. Children: the variable with its bounds, and the type.
		ReDimVariable "redim-variable",
		/// `As Long`, `As New Collection`. Children: the type, then the length of a string.
		AsClause "as-clause",
		/// The name of a type, such as `Long` or `Excel.Range`. Children: the names between the
		/// points, unless the type is part of the language.
		TypeName "type-name",

		// Parts of statements
		/// The arguments of a call. Children: expressions, [`NodeKind::NamedArgument`],
		/// [`NodeKind::OmittedArgument`], [`NodeKind::ByValArgument`] and
		/// [`NodeKind::AddressOf`].
		ArgumentList "argument-list",
		/// `a:=1`. Children: the name and the value.
		NamedArgument "named-argument",
		/// Nothing between two commas.
		OmittedArgument "omitted-argument",
		/// `ByVal` in a call. Child: the value.
		ByValArgument "by-val-argument",
		/// `AddressOf`. Child: the procedure.
		AddressOf "address-of",
		/// `1 To 3`. Children: the first and the last value.
		Range "range",
		/// `Is > 1` in `Case`. Child: the value.
		CaseComparison "case-comparison",
		/// `While` after `Do` or `Loop`. Child: the condition.
		WhileCondition "while-condition",
		/// `Until` after `Do` or `Loop`. Child: the condition.
		UntilCondition "until-condition",
		/// The label that a statement refers to, by its name or its number.
		LabelReference "label-reference",
		/// `#1`. Child: the number.
		FileNumber "file-number",
		/// `For Input`, `Access Read`, `Shared` or `Lock Write` in `Open`.
		FileMode "file-mode",
		/// `Len = 1` in `Open`. Child: the value.
		RecordLength "record-length",
		/// What `Print` writes. Children: expressions and [`NodeKind::OutputPosition`].
		OutputList "output-list",
		/// `Spc(1)` or `Tab(1)`. Child: the number.
		OutputPosition "output-position",
		/// `Step (1, 2)` in `Line` and other drawing methods. Children: the two values.
		Coordinates "coordinates",

		// Expressions
		/// A name. The text can end with the symbol of a type, such as `a$`.
		NameExpression "name-expression",
		/// `Me`.
		MeExpression "me-expression",
		/// `a.b`. Children: the object and the name.
		MemberAccess "member-access",
		/// `a!b`. Children: the object and the name.
		DictionaryAccess "dictionary-access",
		/// `.b` in a `With` block. Child: the name.
		WithMemberAccess "with-member-access",
		/// `!b` in a `With` block. Child: the name.
		WithDictionaryAccess "with-dictionary-access",
		/// `a(1)`, a call or an item of an array. Children: the name and the arguments.
		IndexExpression "index-expression",
		/// `(a)`. Child: the expression.
		ParenthesizedExpression "parenthesized-expression",
		/// `New`. Child: the type.
		NewExpression "new-expression",
		/// `TypeOf a Is b`. Children: the object and the type.
		TypeOfExpression "type-of-expression",
		/// A string.
		StringLiteral "string-literal",
		/// A whole number.
		IntegerLiteral "integer-literal",
		/// A number with decimals.
		FloatLiteral "float-literal",
		/// A date.
		DateLiteral "date-literal",
		/// `True` or `False`.
		BooleanLiteral "boolean-literal",
		/// `Nothing`.
		NothingLiteral "nothing-literal",
		/// `Null`.
		NullLiteral "null-literal",
		/// `Empty`.
		EmptyLiteral "empty-literal",
		/// `-a`. Child: the value.
		Negation "negation",
		/// `+a`. Child: the value.
		UnaryPlus "unary-plus",
		/// `Not a`. Child: the value.
		Not "not",
		/// `a ^ b`. Like the operators that follow, its children are the two values.
		Exponentiation "exponentiation",
		/// `a * b`
		Multiplication "multiplication",
		/// `a / b`
		Division "division",
		/// `a \ b`
		IntegerDivision "integer-division",
		/// `a Mod b`
		Modulo "modulo",
		/// `a + b`
		Addition "addition",
		/// `a - b`
		Subtraction "subtraction",
		/// `a & b`
		Concatenation "concatenation",
		/// `a = b`
		Equal "equal",
		/// `a <> b`
		NotEqual "not-equal",
		/// `a < b`
		Less "less",
		/// `a <= b`
		LessEqual "less-equal",
		/// `a > b`
		Greater "greater",
		/// `a >= b`
		GreaterEqual "greater-equal",
		/// `a Like b`
		Like "like",
		/// `a Is b`
		Is "is",
		/// `a And b`
		And "and",
		/// `a Or b`
		Or "or",
		/// `a Xor b`
		Xor "xor",
		/// `a Eqv b`
		Eqv "eqv",
		/// `a Imp b`
		Imp "imp",
	}
}

/// The code of a module, after it was read by [`crate::parse`].
#[derive(Clone, Debug, Default)]
pub struct SyntaxTree {
	pub(crate) nodes: Vec<Node>,
	pub(crate) statements: Vec<Statement>,
	pub(crate) blocks: Vec<Block>,
	pub(crate) branches: Vec<Branch>,
	pub(crate) comments: Vec<Token>,
	pub(crate) errors: Vec<SyntaxError>,
}

impl SyntaxTree {
	/// The mistakes in the code that is used, in the order of their position. The branches of
	/// `#If` that are not active have none, because the VBA editor does not check them.
	pub fn errors(&self) -> &[SyntaxError] {
		&self.errors
	}

	/// All the statements, also those in the branches that are not active.
	pub fn statements(&self) -> &[Statement] {
		&self.statements
	}

	/// All the blocks, in the order in which they start.
	pub fn blocks(&self) -> &[Block] {
		&self.blocks
	}

	/// All the branches of `#If`, in the order in which they start.
	pub fn branches(&self) -> &[Branch] {
		&self.branches
	}

	/// All the comments.
	pub fn comments(&self) -> &[Token] {
		&self.comments
	}

	/// All the nodes. A node comes after its children.
	pub fn nodes(&self) -> &[Node] {
		&self.nodes
	}

	/// A node.
	pub fn node(&self, id: NodeId) -> &Node {
		&self.nodes[id.index()]
	}

	/// A statement.
	pub fn statement(&self, id: StatementId) -> &Statement {
		&self.statements[id.index()]
	}

	/// A block.
	pub fn block(&self, id: BlockId) -> &Block {
		&self.blocks[id.index()]
	}

	/// A branch.
	pub fn branch(&self, id: BranchId) -> &Branch {
		&self.branches[id.index()]
	}

	/// The parts of a node.
	pub fn children(&self, id: NodeId) -> impl Iterator<Item = NodeId> + Clone + '_ {
		iter::successors(self.node(id).first_child, |&child| self.node(child).next)
	}

	/// The first part of a node that is of some kind.
	pub fn child(&self, id: NodeId, kind: NodeKind) -> Option<NodeId> {
		self.children(id)
			.find(|&child| self.node(child).kind == kind)
	}

	/// The text of a node, in the code that was read.
	pub fn text<'a>(&self, id: NodeId, code: &'a str) -> &'a str {
		let node = self.node(id);
		&code[node.start as usize..node.end as usize]
	}

	/// The text of a name, without the symbol of its type or its brackets.
	pub fn name<'a>(&self, id: NodeId, code: &'a str) -> &'a str {
		plain_name(self.text(id, code))
	}

	/// The procedures and their names, in the order of the code. A property has one for each of
	/// `Get`, `Let` and `Set`.
	pub fn procedures<'a>(&self, code: &'a str) -> impl Iterator<Item = (BlockId, &'a str)> {
		self.blocks
			.iter()
			.enumerate()
			.filter_map(move |(index, block)| {
				let header = self.statement(block.start).node;
				let name = self.child(header, NodeKind::Name)?;
				(block.kind.is_procedure()).then(|| (BlockId::new(index), self.name(name, code)))
			})
	}
}

pub(crate) fn plain_name(text: &str) -> &str {
	match text.strip_prefix('[') {
		Some(rest) => rest.strip_suffix(']').unwrap_or(rest),
		None => text.trim_end_matches(['%', '&', '^', '!', '#', '@', '$']),
	}
}
