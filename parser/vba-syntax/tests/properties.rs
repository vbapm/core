//! What must be true for any text, checked on random and damaged code.

mod common;

use common::Random;
use vba_syntax::{Token, TokenKind, tokenize};

/// Panics if a character is lost or if a token is empty.
#[track_caller]
fn check(code: &str) -> Vec<Token> {
	let tokens = tokenize(code).unwrap();
	let mut position = 0;
	for token in &tokens {
		assert_eq!(token.start, position, "gap in {code:?}");
		assert!(token.end > token.start, "empty token in {code:?}");
		position = token.end;
		// Also checks that no character is cut in half
		let text = token.text(code);
		let lines = text.lines().count();
		let can_continue = matches!(token.kind, TokenKind::Comment);
		assert!(
			lines == 1 || can_continue,
			"{token:?} has several lines in {code:?}"
		);
	}
	assert_eq!(position as usize, code.len(), "end missing in {code:?}");
	tokens
}

const PARTS: &[&str] = &[
	"\"", "\"\"", "'", "Rem", "rem ", " ", "\t", "_", " _", "\r", "\n", "\r\n", "#", "#If", "1",
	"17", ".", "..", "e5", "1/2/2026", "3pm", "&", "&H", "&O", "FF", "%", "^", "!", "@", "$", "[",
	"]", "(", ")", ":", ":=", "=", "<", ">", ",", ";", "?", "+", "-", "*", "/", "\\", "a", "Then",
	"é", "日本", "😊", "\u{a0}", "\u{3000}", "\u{feff}", "\u{2028}", "\u{e48}", "\0", "{", "|",
	"~", "`",
];

#[test]
fn random_code_is_kept() {
	let mut random = Random(0x2026_1231);
	for _ in 0..200_000 {
		let count = random.below(12);
		let code: String = (0..count)
			.map(|_| PARTS[random.below(PARTS.len())])
			.collect();
		check(&code);
	}
}

#[test]
fn lines_are_independent() {
	// Without a continuation, a line is read the same way whatever comes before it
	let mut random = Random(42);
	for _ in 0..50_000 {
		let mut line = || -> String {
			let count = random.below(8);
			let parts = (0..count).map(|_| PARTS[random.below(PARTS.len())]);
			parts
				.filter(|part| !part.contains(['\r', '\n', '_', '\u{feff}']))
				.collect()
		};
		let (first, second) = (line(), line());
		let alone = check(&second);
		let both = check(&format!("{first}\n{second}"));
		let offset = first.len() as u32 + 1;
		let after: Vec<_> = both.iter().filter(|token| token.start >= offset).collect();
		assert_eq!(after.len(), alone.len(), "{second:?} after {first:?}");
		for (a, b) in after.iter().zip(&alone) {
			assert_eq!(
				(a.kind, a.start - offset, a.end - offset),
				(b.kind, b.start, b.end)
			);
		}
	}
}

#[test]
fn unusual_code() {
	for code in [
		"", "\"", "_", " _", " _\r\n", "[", "#", "'", "'\r", "x = 1\0", "&", "&H", "1.",
	] {
		check(code);
	}
	assert_eq!(check("x\u{2028}y").len(), 3);
	assert_eq!(check("\u{feff}x")[0].kind, TokenKind::Whitespace);
}

#[test]
fn long_lines_take_linear_time() {
	// These would take minutes if each token read the rest of the line again
	let size = 1_000_000;
	for part in [
		"#", "# ", "#1", "\"", "[", "_", "_ ", " _", "'", "a!", "1.a", "&H", "&", "(", "rem ",
	] {
		check(&part.repeat(size / part.len()));
	}
}

#[test]
fn names_of_kinds_are_unique() {
	let mut names: Vec<_> = TokenKind::ALL.iter().map(|kind| kind.name()).collect();
	names.sort_unstable();
	names.dedup();
	assert_eq!(names.len(), TokenKind::ALL.len());
}
