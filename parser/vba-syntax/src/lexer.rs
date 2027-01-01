use std::fmt;

use crate::date::is_date;
use crate::token::{Token, TokenKind};

/// The code is larger than 4 GB, so its positions don't fit in a token.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub struct TooLong;

impl fmt::Display for TooLong {
	fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
		formatter.write_str("the code is larger than 4 GB")
	}
}

impl std::error::Error for TooLong {}

/// Splits the code into tokens. See [`Lexer`].
pub fn tokenize(code: &str) -> Result<Vec<Token>, TooLong> {
	let mut tokens = Vec::with_capacity(code.len() / 4);
	tokens.extend(Lexer::new(code)?);
	Ok(tokens)
}

/// Reads the code once, from start to end, and gives one token at a time.
///
/// - It accepts any text. The tokens follow each other without gaps, so joining them gives back
///   the exact code.
/// - All the branches of `#If` are read.
/// - A mistake does not go past the end of its line. A string without a closing quote ends there,
///   or before ` _` if the statement continues, as in the VBA editor.
#[derive(Clone, Debug)]
pub struct Lexer<'a> {
	code: &'a str,
	position: usize,
	/// The token just before, of any kind.
	previous: Option<TokenKind>,
	/// The last token of the statement that is not a space or a continuation.
	previous_code: Option<TokenKind>,
}

impl<'a> Lexer<'a> {
	/// Starts to read the code.
	pub fn new(code: &'a str) -> Result<Self, TooLong> {
		if u32::try_from(code.len()).is_err() {
			return Err(TooLong);
		}
		Ok(Lexer {
			code,
			position: 0,
			previous: None,
			previous_code: None,
		})
	}

	fn byte(&self, position: usize) -> Option<u8> {
		self.code.as_bytes().get(position).copied()
	}

	/// The kind of the token that starts at the current position, and where it ends.
	fn read(&self, first: u8) -> (TokenKind, usize) {
		use TokenKind::*;
		let start = self.position;
		let next = self.byte(start + 1);
		let one = |kind| (kind, start + 1);
		let two = |kind| (kind, start + 2);
		// The editor reads `a And&HFF` as `a And HFF`: a symbol directly after a word is its type,
		// even if the word is a keyword.
		let after_name = self.previous == Some(Name);
		match first {
			b'\r' | b'\n' => (Newline, self.after_newline(start).unwrap_or(start + 1)),
			b'\'' => (Comment, self.comment_end(start + 1)),
			b'"' => (String, self.string_end(start + 1)),
			b'[' => (BracketedName, self.bracket_end(start + 1)),
			b'0'..=b'9' => self.number(start),
			b'.' if next.is_some_and(|byte| byte.is_ascii_digit()) => self.number(start),
			b'_' => match self.continuation_end(start) {
				Some(end) if self.previous == Some(Whitespace) => (Continuation, end),
				_ => one(Unknown),
			},
			b'%' | b'&' | b'^' | b'#' | b'@' | b'$' if after_name => one(TypeSuffix),
			b'!' if after_name && !self.starts_member(start + 1) => one(TypeSuffix),
			b'&' => match self.radix_end(start) {
				Some(end) => (Integer, end),
				None => one(Ampersand),
			},
			b'#' if self.previous_code.is_none() => one(Directive),
			b'#' => match self.date_end(start) {
				Some(end) => (Date, end),
				None => one(Hash),
			},
			b':' if next == Some(b'=') => two(ColonEqual),
			b':' => one(Colon),
			b'<' if next == Some(b'>') => two(NotEqual),
			b'<' if next == Some(b'=') => two(LessEqual),
			b'<' => one(Less),
			b'>' if next == Some(b'<') => two(NotEqual),
			b'>' if next == Some(b'=') => two(GreaterEqual),
			b'>' => one(Greater),
			b'=' if next == Some(b'<') => two(LessEqual),
			b'=' if next == Some(b'>') => two(GreaterEqual),
			b'=' => one(Equal),
			b',' => one(Comma),
			b';' => one(Semicolon),
			b'.' => one(Dot),
			b'!' => one(Bang),
			b'(' => one(LeftParen),
			b')' => one(RightParen),
			b'?' => one(Question),
			b'+' => one(Plus),
			b'-' => one(Minus),
			b'*' => one(Star),
			b'/' => one(Slash),
			b'\\' => one(Backslash),
			b'^' => one(Caret),
			_ => self.word(start),
		}
	}

	/// A space, a name, a `Rem` comment or an unknown character.
	fn word(&self, start: usize) -> (TokenKind, usize) {
		let spaces = self.spaces_end(start);
		if spaces > start {
			return (TokenKind::Whitespace, spaces);
		}
		let end = self.name_end(start);
		if end == start {
			let length = self.code[start..].chars().next().map_or(1, char::len_utf8);
			return (TokenKind::Unknown, start + length);
		}
		let is_member = matches!(self.previous_code, Some(TokenKind::Dot | TokenKind::Bang));
		if end - start == 3 && !is_member && self.code[start..end].eq_ignore_ascii_case("rem") {
			return (TokenKind::Comment, self.comment_end(end));
		}
		(TokenKind::Name, end)
	}

	fn spaces_end(&self, mut position: usize) -> usize {
		loop {
			match self.byte(position) {
				// The specification also lists the old end-of-medium character
				Some(b' ' | b'\t' | 0x19) => position += 1,
				Some(byte) if !byte.is_ascii() => match self.code[position..].chars().next() {
					Some(char) if is_wide_space(char) || (char == '\u{feff}' && position == 0) => {
						position += char.len_utf8();
					}
					_ => return position,
				},
				_ => return position,
			}
		}
	}

	fn name_end(&self, start: usize) -> usize {
		let mut position = start;
		loop {
			match self.byte(position) {
				Some(b'a'..=b'z' | b'A'..=b'Z') => position += 1,
				Some(b'0'..=b'9' | b'_') if position > start => position += 1,
				Some(byte) if !byte.is_ascii() => match self.code[position..].chars().next() {
					Some(char) if is_name_char(char, position == start) => {
						position += char.len_utf8();
					}
					_ => return position,
				},
				_ => return position,
			}
		}
	}

	/// Whether the name of a member follows, as in `a!b` or `a![b c]`.
	fn starts_member(&self, position: usize) -> bool {
		self.byte(position) == Some(b'[') || self.name_end(position) > position
	}

	/// The position after the line ending that starts here, if there is one.
	fn after_newline(&self, position: usize) -> Option<usize> {
		match self.byte(position)? {
			b'\r' if self.byte(position + 1) == Some(b'\n') => Some(position + 2),
			b'\r' | b'\n' => Some(position + 1),
			_ => None,
		}
	}

	/// The end of the continuation whose underscore is here, if it is one. The editor accepts
	/// spaces after the underscore.
	fn continuation_end(&self, underscore: usize) -> Option<usize> {
		if self.byte(underscore) != Some(b'_') {
			return None;
		}
		self.after_newline(self.spaces_end(underscore + 1))
	}

	/// The first position after `position`, on the same line, that `stop` accepts or that ends the
	/// text of the line.
	fn find(&self, position: usize, stop: impl Fn(u8) -> bool) -> usize {
		let bytes = &self.code.as_bytes()[position..];
		let found = bytes
			.iter()
			.position(|&byte| matches!(byte, b'\r' | b'\n') || stop(byte));
		found.map_or(self.code.len(), |offset| position + offset)
	}

	fn comment_end(&self, mut position: usize) -> usize {
		loop {
			let end = self.find(position, |_| false);
			match self.continuation_before(position, end) {
				Some(underscore) => {
					position = self.continuation_end(underscore).unwrap_or(end);
				}
				None => return end,
			}
		}
	}

	/// The underscore at the end of a line that continues. `end` is the end of the line, and
	/// `start` the position from which the line was read.
	fn continuation_before(&self, start: usize, end: usize) -> Option<usize> {
		self.after_newline(end)?;
		let line = self.code[start..end].trim_end_matches(is_space);
		let before = line.strip_suffix('_')?;
		before.ends_with(is_space).then_some(start + before.len())
	}

	/// The end of a string or a bracket that is not closed on its line.
	fn unclosed_end(&self, start: usize, end: usize) -> usize {
		match self.continuation_before(start, end) {
			Some(underscore) => {
				start
					+ self.code[start..underscore]
						.trim_end_matches(is_space)
						.len()
			}
			None => end,
		}
	}

	fn string_end(&self, start: usize) -> usize {
		let mut position = start;
		loop {
			position = self.find(position, |byte| byte == b'"');
			if self.byte(position) != Some(b'"') {
				return self.unclosed_end(start, position);
			}
			if self.byte(position + 1) != Some(b'"') {
				return position + 1;
			}
			position += 2;
		}
	}

	fn bracket_end(&self, start: usize) -> usize {
		let end = self.find(start, |byte| byte == b']');
		if self.byte(end) == Some(b']') {
			end + 1
		} else {
			self.unclosed_end(start, end)
		}
	}

	fn date_end(&self, start: usize) -> Option<usize> {
		let end = self.find(start + 1, |byte| byte == b'#');
		(self.byte(end) == Some(b'#') && is_date(&self.code[start + 1..end])).then_some(end + 1)
	}

	fn digits_end(&self, position: usize, is_digit: impl Fn(u8) -> bool) -> usize {
		let digits = self.code.as_bytes()[position..].iter();
		position + digits.take_while(|&&byte| is_digit(byte)).count()
	}

	fn number(&self, start: usize) -> (TokenKind, usize) {
		let digit = |byte: u8| byte.is_ascii_digit();
		let mut kind = TokenKind::Integer;
		let mut end = self.digits_end(start, digit);
		// `1.` is a number, but the point of `1.a` is not part of it
		if self.byte(end) == Some(b'.')
			&& (self.exponent_end(end + 1).is_some() || self.name_end(end + 1) == end + 1)
		{
			kind = TokenKind::Float;
			end = self.digits_end(end + 1, digit);
		}
		if let Some(exponent) = self.exponent_end(end) {
			kind = TokenKind::Float;
			end = exponent;
		}
		match self.byte(end) {
			Some(b'!' | b'#' | b'@') => (TokenKind::Float, end + 1),
			Some(b'%' | b'&' | b'^') if kind == TokenKind::Integer => (kind, end + 1),
			_ => (kind, end),
		}
	}

	fn exponent_end(&self, position: usize) -> Option<usize> {
		if !matches!(self.byte(position)?, b'e' | b'E' | b'd' | b'D') {
			return None;
		}
		let sign = usize::from(matches!(self.byte(position + 1), Some(b'+' | b'-')));
		let digits = position + 1 + sign;
		let end = self.digits_end(digits, |byte| byte.is_ascii_digit());
		(end > digits).then_some(end)
	}

	/// The end of a number such as `&HFF`, `&O17` or `&17`. Without a digit, `&` joins strings, as
	/// in `"a"&other`.
	fn radix_end(&self, start: usize) -> Option<usize> {
		let octal = |byte| matches!(byte, b'0'..=b'7');
		let (digits, end) = match self.byte(start + 1)? {
			b'h' | b'H' => (
				start + 2,
				self.digits_end(start + 2, |byte| byte.is_ascii_hexdigit()),
			),
			b'o' | b'O' => (start + 2, self.digits_end(start + 2, octal)),
			_ => (start + 1, self.digits_end(start + 1, octal)),
		};
		if end == digits {
			return None;
		}
		Some(end + usize::from(matches!(self.byte(end), Some(b'%' | b'&' | b'^'))))
	}
}

impl Iterator for Lexer<'_> {
	type Item = Token;

	fn next(&mut self) -> Option<Token> {
		let first = self.byte(self.position)?;
		let (kind, end) = self.read(first);
		let token = Token {
			kind,
			start: self.position as u32,
			end: end as u32,
		};
		self.position = end;
		self.previous = Some(kind);
		match kind {
			TokenKind::Newline => self.previous_code = None,
			TokenKind::Whitespace | TokenKind::Continuation => {}
			_ => self.previous_code = Some(kind),
		}
		Some(token)
	}
}

impl std::iter::FusedIterator for Lexer<'_> {}

fn is_space(char: char) -> bool {
	matches!(char, ' ' | '\t' | '\u{19}') || is_wide_space(char)
}

/// The spaces outside ASCII. The no-break space is missing on purpose, see [`is_name_char`].
fn is_wide_space(char: char) -> bool {
	matches!(
		char,
		'\u{1680}' | '\u{2000}'..='\u{200a}' | '\u{202f}' | '\u{205f}' | '\u{3000}'
	)
}

/// Whether a character outside ASCII can be in a name. The editor accepts the no-break space in
/// names, even as the first character.
fn is_name_char(char: char, first: bool) -> bool {
	char == '\u{a0}'
		|| if first {
			unicode_ident::is_xid_start(char)
		} else {
			unicode_ident::is_xid_continue(char)
		}
}
