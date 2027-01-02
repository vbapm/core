use crate::kinds::named_kinds;

/// A part of the code. Positions are bytes of the UTF-8 text.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub struct Token {
	/// What the token is.
	pub kind: TokenKind,
	/// Position of the first byte.
	pub start: u32,
	/// Position after the last byte.
	pub end: u32,
}

impl Token {
	/// The text of the token, in the code it was read from.
	pub fn text<'a>(&self, code: &'a str) -> &'a str {
		&code[self.start as usize..self.end as usize]
	}
}

named_kinds! {
	/// What a token is.
	///
	/// Keywords are [`TokenKind::Name`]: most of them are only keywords in some statements, which
	/// is for the parser to decide.
	TokenKind {
		/// Spaces and tabs. A byte order mark at the start of the code counts as one.
		Whitespace "whitespace",
		/// The end of a line, unless it is continued.
		Newline "newline",
		/// ` _` and the end of the line, when the statement continues on the next one. The spaces
		/// before the underscore are a separate token.
		Continuation "continuation",
		/// A comment that starts with `'` or `Rem`, with the lines it continues on.
		Comment "comment",
		/// A string with its quotes. The closing one can be missing, see [`crate::Lexer`].
		String "string",
		/// A name or a keyword.
		Name "name",
		/// A name in brackets, such as `[My name]`. The closing bracket can be missing.
		BracketedName "bracketed-name",
		/// One of `%&^!#@$` directly after a name, which gives its type.
		TypeSuffix "type-suffix",
		/// A whole number, with its type suffix. Also hexadecimal and octal numbers.
		Integer "integer",
		/// A number with decimals, an exponent or a suffix such as `#`.
		Float "float",
		/// A date or a time between `#`.
		Date "date",
		/// The `#` at the start of a line such as `#If`.
		Directive "directive",
		/// `#` before a file number.
		Hash "hash",
		/// `:` between statements or after a label.
		Colon "colon",
		/// `:=` before the value of a named argument.
		ColonEqual "colon-equal",
		/// `,`
		Comma "comma",
		/// `;`
		Semicolon "semicolon",
		/// `.`
		Dot "dot",
		/// `!` before the name of a member.
		Bang "bang",
		/// `(`
		LeftParen "left-paren",
		/// `)`
		RightParen "right-paren",
		/// `?`, short for `Print`.
		Question "question",
		/// `+`
		Plus "plus",
		/// `-`
		Minus "minus",
		/// `*`
		Star "star",
		/// `/`
		Slash "slash",
		/// `\`, the division of whole numbers.
		Backslash "backslash",
		/// `^`
		Caret "caret",
		/// `&`
		Ampersand "ampersand",
		/// `=`
		Equal "equal",
		/// `<>`, or `><` that the editor changes to it.
		NotEqual "not-equal",
		/// `<`
		Less "less",
		/// `<=`, or `=<` that the editor changes to it.
		LessEqual "less-equal",
		/// `>`
		Greater "greater",
		/// `>=`, or `=>` that the editor changes to it.
		GreaterEqual "greater-equal",
		/// A character that has no meaning in VBA.
		Unknown "unknown",
	}
}
