//! Compares the parser with what Excel 16.0 (build 20625) does with about 1,700 pieces of code.
//!
//! Each line of the files is a piece of code, where `\n` is the end of a line. It starts with the
//! answer of Excel:
//!
//! - `yes`: it is accepted
//! - `no`: it is refused
//! - `yes!` and `no!`: the same, but the parser is known to answer the opposite
//!
//! For `procedure.txt` and `module.txt`, the code was given to the editor, which rewrites the lines
//! that it accepts. It does not look at the blocks, so their errors are ignored here. For
//! `blocks.txt`, the code was compiled in a function, after the declarations before `||`.

use vba_syntax::{ErrorKind, SyntaxError, parse};

#[test]
fn statements_in_procedures() {
	compare(include_str!("lines/procedure.txt"), |code| {
		let starts = |word| code.starts_with(word);
		let before = match code {
			_ if starts("case") || starts("end select") => "Select Case a\n",
			_ if starts("else") || starts("end if") => "If a Then\n",
			_ if starts("end with") => "With a\n",
			_ if starts("loop") => "Do\n",
			_ if starts("next") => "For i = 1 To 2\n",
			_ if starts("wend") => "While a\n",
			_ => "",
		};
		(
			format!("Sub Test()\n{before}{code}\nEnd Sub\n"),
			is_about_line,
		)
	});
}

#[test]
fn lines_outside_procedures() {
	compare(include_str!("lines/module.txt"), |code| {
		let is_if = code.starts_with("#if") || code.starts_with("# if");
		let after = if is_if { "\n#End If" } else { "" };
		let before = match code {
			_ if code.starts_with("end sub") => "Sub a()\n",
			_ if code.starts_with("end type") => "Type a\nb As Long\n",
			_ => "",
		};
		(format!("{before}{code}{after}\n"), is_about_line)
	});
}

#[test]
fn blocks() {
	compare(include_str!("lines/blocks.txt"), |code| {
		let (declarations, body) = code.split_once("||").unwrap_or(("", code));
		let code = format!("{declarations}\nFunction Test()\n{body}\nEnd Function\n");
		(code, |_| true)
	});
}

type Filter = fn(&SyntaxError) -> bool;

/// Whether the mistake would be reported when the line is typed, and not when it is compiled.
fn is_about_line(error: &SyntaxError) -> bool {
	!matches!(
		error.kind,
		ErrorKind::MissingEnd(_)
			| ErrorKind::NoBlock(_)
			| ErrorKind::ExitOutside
			| ErrorKind::BeforeCase
			| ErrorKind::OutsideProcedure
			| ErrorKind::InsideProcedure
			| ErrorKind::AfterProcedure
	)
}

fn compare(lines: &str, prepare: impl Fn(&str) -> (String, Filter)) {
	let mut wrong = Vec::new();
	let mut count = 0;
	for line in lines.lines().filter(|line| !line.starts_with('#')) {
		let (answer, code) = line.split_once(' ').expect("a line without an answer");
		// What the parser should answer
		let is_accepted = match answer {
			"yes" | "no!" => true,
			"no" | "yes!" => false,
			_ => panic!("unknown answer in {line:?}"),
		};
		let (code, filter) = prepare(&code.trim_start().replace("\\n", "\n"));
		let tree = parse(&code).unwrap();
		// The blocks are never complete in a single line. For a line that is refused, any other
		// error is right, since the editor only says that there is one.
		let is_refused = answer.starts_with("no");
		let errors: Vec<_> = tree
			.errors()
			.iter()
			.filter(|error| match error.kind {
				ErrorKind::MissingEnd(_) => filter(error),
				_ => is_refused || filter(error),
			})
			.map(|error| error.kind.to_string())
			.collect();
		if errors.is_empty() != is_accepted {
			wrong.push(format!("{line}   {errors:?}"));
		}
		count += 1;
	}
	assert!(count > 50);
	assert!(wrong.is_empty(), "{}", wrong.join("\n"));
}
