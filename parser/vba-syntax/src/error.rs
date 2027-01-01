use std::fmt;

use crate::tree::BlockKind;

/// A mistake in the syntax.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub struct SyntaxError {
	/// What is wrong.
	pub kind: ErrorKind,
	/// Position of the first byte of the text with the mistake. When something is missing, it is
	/// where it should be.
	pub start: u32,
	/// Position after the last byte.
	pub end: u32,
}

/// What is wrong in the code.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
#[non_exhaustive]
pub enum ErrorKind {
	/// Something else has to be here, such as an expression.
	Expected(&'static str),
	/// The statement is complete, but more text follows.
	Unexpected,
	/// A character that has no meaning in VBA.
	UnknownCharacter,
	/// A `&` directly after a name gives its type, so it cannot join the next value.
	SpaceBeforeAmpersand,
	/// A block without its end, such as `For` without `Next`.
	MissingEnd(BlockKind),
	/// The end or the middle of a block that is not open, such as `Next` without `For`.
	NoBlock(&'static str),
	/// `End Sub` for a `Function`, for example.
	WrongEnd(BlockKind),
	/// `Type` or `Enum` without members.
	NoMembers,
	/// `Next` with another variable than its `For`.
	WrongVariable,
	/// `Exit` for a block that is not around it.
	ExitOutside,
	/// `Else`, `ElseIf` or `Case` after the `Else` of the same block.
	AfterElse,
	/// `Loop` with a condition when `Do` already has one.
	TwoConditions,
	/// A statement between `Select Case` and the first `Case`.
	BeforeCase,
	/// An `If` with `End If`, or its `Else`, after another statement of the same line.
	NotFirst,
	/// A statement that is only allowed in a procedure.
	OutsideProcedure,
	/// A declaration that is not allowed in a procedure.
	InsideProcedure,
	/// A declaration after the first procedure of the module.
	AfterProcedure,
	/// A statement that a declaration file cannot have.
	NotDeclaration,
	/// A declaration in the wrong part of a declaration file. The text tells where it can be.
	WrongPlace(&'static str),
	/// `End Sub` in a declaration file, where procedures only have their first line.
	ProcedureEnd,
	/// Too many expressions inside each other.
	TooDeep,
}

impl ErrorKind {
	/// The name of the kind outside Rust. It does not change between versions, so files can refer
	/// to it.
	pub const fn name(self) -> &'static str {
		match self {
			ErrorKind::Expected(_) => "expected",
			ErrorKind::Unexpected => "unexpected",
			ErrorKind::UnknownCharacter => "unknown-character",
			ErrorKind::SpaceBeforeAmpersand => "space-before-ampersand",
			ErrorKind::MissingEnd(_) => "missing-end",
			ErrorKind::NoBlock(_) => "no-block",
			ErrorKind::WrongEnd(_) => "wrong-end",
			ErrorKind::NoMembers => "no-members",
			ErrorKind::WrongVariable => "wrong-variable",
			ErrorKind::ExitOutside => "exit-outside",
			ErrorKind::AfterElse => "after-else",
			ErrorKind::TwoConditions => "two-conditions",
			ErrorKind::BeforeCase => "before-case",
			ErrorKind::NotFirst => "not-first",
			ErrorKind::OutsideProcedure => "outside-procedure",
			ErrorKind::InsideProcedure => "inside-procedure",
			ErrorKind::AfterProcedure => "after-procedure",
			ErrorKind::NotDeclaration => "not-declaration",
			ErrorKind::WrongPlace(_) => "wrong-place",
			ErrorKind::ProcedureEnd => "procedure-end",
			ErrorKind::TooDeep => "too-deep",
		}
	}
}

impl fmt::Display for ErrorKind {
	fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
		let text = match self {
			ErrorKind::Expected(what) => return write!(formatter, "Expected {what}"),
			ErrorKind::WrongPlace(place) => return write!(formatter, "This is {place}"),
			ErrorKind::MissingEnd(block) => {
				return write!(
					formatter,
					"`{}` without `{}`",
					block.keyword(),
					block.end_keyword()
				);
			}
			ErrorKind::NoBlock(word) => {
				return write!(formatter, "`{word}` without the start of its block");
			}
			ErrorKind::WrongEnd(block) => {
				return write!(
					formatter,
					"`{}` must end with `{}`",
					block.keyword(),
					block.end_keyword()
				);
			}
			ErrorKind::Unexpected => "The statement should end before this",
			ErrorKind::UnknownCharacter => "This character has no meaning in VBA",
			ErrorKind::SpaceBeforeAmpersand => {
				"Add a space before `&`, otherwise it gives the type of the name"
			}
			ErrorKind::NoMembers => "This block needs at least one member",
			ErrorKind::WrongVariable => "This is not the variable of the last `For`",
			ErrorKind::ExitOutside => "`Exit` is not inside such a block",
			ErrorKind::AfterElse => "This cannot follow the `Else` of the block",
			ErrorKind::TwoConditions => "`Do` and `Loop` cannot both have a condition",
			ErrorKind::BeforeCase => "Only `Case` can follow `Select Case`",
			ErrorKind::NotFirst => "This must be the first statement of its line",
			ErrorKind::OutsideProcedure => "This is only allowed in a procedure",
			ErrorKind::InsideProcedure => "This is not allowed in a procedure",
			ErrorKind::AfterProcedure => "Declarations must be before the first procedure",
			ErrorKind::NotDeclaration => "Only declarations are allowed in this file",
			ErrorKind::ProcedureEnd => "A procedure has no body and no `End` in a declaration file",
			ErrorKind::TooDeep => "Too many expressions inside each other",
		};
		formatter.write_str(text)
	}
}
