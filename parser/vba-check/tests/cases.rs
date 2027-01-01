//! Compares the checks with what Excel 16.0 (build 20625, 64 bits) answers when it compiles about
//! 940 small modules.
//!
//! Each line of the files is a module, where `\n` is the end of a line. It starts with the answer of
//! Excel and the kind of module, `S` for a standard one and `C` for a class:
//!
//! - `yes`: it compiles
//! - `no`: it does not compile
//! - `no!`: the same, but the mistake is known to be missed
//!
//! There is no `yes!`: correct code must never get a mistake.

use vba_check::{ModuleKind, check};
use vba_syntax::parse;

#[test]
fn names() {
	compare(include_str!("cases/names.txt"));
}

#[test]
fn assignments() {
	compare(include_str!("cases/assignments.txt"));
}

#[test]
fn values() {
	compare(include_str!("cases/values.txt"));
}

#[test]
fn arguments() {
	compare(include_str!("cases/arguments.txt"));
}

#[test]
fn properties() {
	compare(include_str!("cases/properties.txt"));
}

#[test]
fn results() {
	compare(include_str!("cases/results.txt"));
}

#[test]
fn redim() {
	compare(include_str!("cases/redim.txt"));
}

#[test]
fn constants() {
	compare(include_str!("cases/constants.txt"));
}

#[test]
fn enums() {
	compare(include_str!("cases/enums.txt"));
}

#[test]
fn more() {
	compare(include_str!("cases/more.txt"));
}

fn compare(lines: &str) {
	let mut wrong = Vec::new();
	let lines = lines.lines().filter(|line| !line.starts_with('#'));
	for line in lines {
		let (answer, case) = line.split_once(' ').expect("a line without an answer");
		let (kind, code) = case.trim_start().split_once('|').expect("no kind");
		let kind = match kind {
			"S" => ModuleKind::Standard,
			"C" => ModuleKind::Class,
			_ => panic!("unknown kind in {line:?}"),
		};
		let code = code.replace("\\n", "\n");
		let tree = parse(&code).unwrap();
		let mut messages: Vec<_> = tree
			.errors()
			.iter()
			.map(|error| error.kind.to_string())
			.collect();
		let problems = check(&code, &tree, kind);
		messages.extend(problems.iter().map(|problem| problem.message(&code)));
		let should_report = match answer {
			"no" => true,
			"yes" | "no!" => false,
			_ => panic!("unknown answer in {line:?}"),
		};
		if messages.is_empty() == should_report {
			wrong.push(format!("{line}   {messages:?}"));
		}
	}
	assert!(wrong.is_empty(), "\n{}", wrong.join("\n"));
}
