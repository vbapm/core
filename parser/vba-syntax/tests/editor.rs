//! What the VBA editor of Excel 16.0 (build 20625) does. Each line was given to the editor, which
//! rewrites the lines it understands: `x=a or#1/2/2026#` becomes `x = a Or 1 / 2 / 2026#`. The
//! lines it does not understand stay as they are.

use vba_syntax::TokenKind::{self, *};
use vba_syntax::tokenize;

/// Compares the tokens without the spaces.
#[track_caller]
fn assert_tokens(code: &str, expected: &[(TokenKind, &str)]) {
	let tokens = tokenize(code).unwrap();
	let actual: Vec<_> = tokens
		.iter()
		.filter(|token| token.kind != Whitespace)
		.map(|token| (token.kind, token.text(code)))
		.collect();
	assert_eq!(actual, expected, "in {code:?}");
}

/// Compares the tokens after `x = `.
#[track_caller]
fn assert_value(value: &str, expected: &[(TokenKind, &str)]) {
	let start = [(Name, "x"), (Equal, "=")];
	assert_tokens(&format!("x = {value}"), &[&start, expected].concat());
}

#[test]
fn symbol_after_a_word_is_its_type() {
	assert_value(
		"a or#1/2/2026#",
		&[
			(Name, "a"),
			(Name, "or"),
			(TypeSuffix, "#"),
			(Integer, "1"),
			(Slash, "/"),
			(Integer, "2"),
			(Slash, "/"),
			(Float, "2026#"),
		],
	);
	assert_value(
		"a and&HFF",
		&[(Name, "a"), (Name, "and"), (TypeSuffix, "&"), (Name, "HFF")],
	);
	assert_value(
		"a$&\"b\"",
		&[
			(Name, "a"),
			(TypeSuffix, "$"),
			(Ampersand, "&"),
			(String, "\"b\""),
		],
	);
	assert_tokens(
		"print#1, a",
		&[
			(Name, "print"),
			(TypeSuffix, "#"),
			(Integer, "1"),
			(Comma, ","),
			(Name, "a"),
		],
	);
	for suffix in ["%", "&", "^", "!", "#", "@", "$"] {
		assert_value(
			&format!("a{suffix}+b"),
			&[(Name, "a"), (TypeSuffix, suffix), (Plus, "+"), (Name, "b")],
		);
	}
}

#[test]
fn exclamation_mark_before_a_member() {
	assert_value("a!b", &[(Name, "a"), (Bang, "!"), (Name, "b")]);
	assert_value(
		"a![b c]",
		&[(Name, "a"), (Bang, "!"), (BracketedName, "[b c]")],
	);
	assert_value("a!", &[(Name, "a"), (TypeSuffix, "!")]);
}

#[test]
fn ampersand() {
	assert_value(
		"\"a\"&9",
		&[(String, "\"a\""), (Ampersand, "&"), (Integer, "9")],
	);
	assert_value(
		"\"a\"&other",
		&[(String, "\"a\""), (Ampersand, "&"), (Name, "other")],
	);
	assert_value(
		"[a]&9",
		&[(BracketedName, "[a]"), (Ampersand, "&"), (Integer, "9")],
	);
	// Not accepted: `&1` is an octal number, and `&he` a hexadecimal one
	assert_value("\"a\"&1", &[(String, "\"a\""), (Integer, "&1")]);
	assert_value(
		"\"a\"&hello",
		&[(String, "\"a\""), (Integer, "&he"), (Name, "llo")],
	);
}

#[test]
fn numbers() {
	for number in ["&17", "&O17", "&HFF&", "&hff^", "12345678901", "1%"] {
		assert_value(number, &[(Integer, number)]);
	}
	for number in ["1.", "1.e5", "1.5D3", ".5", "1d5", "1e+5", "1#", "1!", "1@"] {
		assert_value(number, &[(Float, number)]);
	}
	assert_value(
		"&HFF&+&O17%",
		&[(Integer, "&HFF&"), (Plus, "+"), (Integer, "&O17%")],
	);
	assert_value(".e5", &[(Dot, "."), (Name, "e5")]);
	// Not accepted
	assert_value("1e", &[(Integer, "1"), (Name, "e")]);
	assert_value("1.a", &[(Integer, "1"), (Dot, "."), (Name, "a")]);
}

#[test]
fn dates() {
	for date in [
		"#1/2/2026#",
		"# 1/2/2026 #",
		"#1-2-2026#",
		"#1/2#",
		"#1 2 2026#",
		"#2026-01-02#",
		"#jan 5, 2026#",
		"#5 january 2026 3pm#",
		"#1/2/2026 3:4:5a#",
		"#3:04#",
		"#3 pm#",
		"#13:04:05 pm#",
	] {
		assert_value(date, &[(Date, date)]);
	}
	for text in ["##", "# #", "#a#", "#1#", "#1/2/2026 3#", "#jan.5,2026#"] {
		let code = format!("x = {text}");
		let tokens = tokenize(&code).unwrap();
		assert!(tokens.iter().all(|token| token.kind != Date), "in {code:?}");
	}
	// Not accepted because of the 2026 seconds, but written as a time
	assert_value("#1.2.2026#", &[(Date, "#1.2.2026#")]);
	assert_tokens(
		"Print #1, #2/3/2026#",
		&[
			(Name, "Print"),
			(Hash, "#"),
			(Integer, "1"),
			(Comma, ","),
			(Date, "#2/3/2026#"),
		],
	);
}

#[test]
fn comparisons_in_both_orders() {
	for (text, kind) in [
		("<=", LessEqual),
		("=<", LessEqual),
		(">=", GreaterEqual),
		("=>", GreaterEqual),
		("<>", NotEqual),
		("><", NotEqual),
	] {
		assert_value(
			&format!("a{text}b"),
			&[(Name, "a"), (kind, text), (Name, "b")],
		);
	}
	// The editor joins these, which is left to the parser
	assert_value(
		"a< =b",
		&[(Name, "a"), (Less, "<"), (Equal, "="), (Name, "b")],
	);
}

#[test]
fn rem_comments() {
	assert_tokens(
		"If a Then Rem it's \"a",
		&[
			(Name, "If"),
			(Name, "a"),
			(Name, "Then"),
			(Comment, "Rem it's \"a"),
		],
	);
	assert_tokens("10 rem it's", &[(Integer, "10"), (Comment, "rem it's")]);
	for comment in [
		"rem",
		"rem\tx",
		"rem\"x",
		"rem'x",
		"rem:x=1",
		"rem c _\n x\"y",
	] {
		assert_tokens(comment, &[(Comment, comment)]);
	}
	assert_tokens("remx", &[(Name, "remx")]);
	assert_tokens("rem_", &[(Name, "rem_")]);
	assert_tokens(
		"a.rem \"x\"",
		&[(Name, "a"), (Dot, "."), (Name, "rem"), (String, "\"x\"")],
	);
	assert_tokens("a!rem", &[(Name, "a"), (Bang, "!"), (Name, "rem")]);
}

#[test]
fn continuations() {
	assert_value(
		"a+ _\n1",
		&[
			(Name, "a"),
			(Plus, "+"),
			(Continuation, "_\n"),
			(Integer, "1"),
		],
	);
	assert_value(
		"a+ _  \r\n1",
		&[
			(Name, "a"),
			(Plus, "+"),
			(Continuation, "_  \r\n"),
			(Integer, "1"),
		],
	);
	assert_value(
		"a+ _\n _\n1",
		&[
			(Name, "a"),
			(Plus, "+"),
			(Continuation, "_\n"),
			(Continuation, "_\n"),
			(Integer, "1"),
		],
	);
	assert_value("a_\ny", &[(Name, "a_"), (Newline, "\n"), (Name, "y")]);
	// Not accepted
	assert_value(
		"a+_\n1",
		&[
			(Name, "a"),
			(Plus, "+"),
			(Unknown, "_"),
			(Newline, "\n"),
			(Integer, "1"),
		],
	);
}

#[test]
fn string_without_a_closing_quote() {
	assert_value("\"a_\ny", &[(String, "\"a_"), (Newline, "\n"), (Name, "y")]);
	// It ends before the continuation: the editor writes `"it's" _`
	assert_value(
		"\"it's _\n & y",
		&[
			(String, "\"it's"),
			(Continuation, "_\n"),
			(Ampersand, "&"),
			(Name, "y"),
		],
	);
	assert_value(
		"\"a\t_  \ny",
		&[(String, "\"a"), (Continuation, "_  \n"), (Name, "y")],
	);
	assert_value(
		"\"a \"\" _\ny",
		&[(String, "\"a \"\""), (Continuation, "_\n"), (Name, "y")],
	);
	assert_value("\"a _\"", &[(String, "\"a _\"")]);
}

#[test]
fn directives_only_start_a_line() {
	assert_tokens(" #if a", &[(Directive, "#"), (Name, "if"), (Name, "a")]);
	assert_tokens(
		"x: #if a",
		&[
			(Name, "x"),
			(Colon, ":"),
			(Hash, "#"),
			(Name, "if"),
			(Name, "a"),
		],
	);
}

#[test]
fn no_break_space_is_part_of_names() {
	assert_tokens(
		"\u{a0}x=a\u{a0}b",
		&[(Name, "\u{a0}x"), (Equal, "="), (Name, "a\u{a0}b")],
	);
}

#[test]
fn print_shorthand() {
	assert_tokens("? a", &[(Question, "?"), (Name, "a")]);
}
