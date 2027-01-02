//! Compares the checks with what Excel 16.0 (build 20625, 64 bits) answers when it compiles small
//! projects with several modules.
//!
//! The lines are like those of `cases.rs`, with ` ## ` between the modules. Before the code, there is
//! the name of the module and what it is:
//!
//! - `S`: a standard module
//! - `C` or `I`: a class
//! - `P`: a class with an object of its own (`VB_PredeclaredId`)
//! - `D`: a document
//!
//! `no!` is for a mistake that is known to be missed. A project that compiles must never get one.

use std::num::NonZeroUsize;

use vba_check::{File, ModuleKind, Surroundings, check_project};

#[test]
fn names() {
	compare(include_str!("projects/names.txt"));
}

#[test]
fn types() {
	compare(include_str!("projects/types.txt"));
}

#[test]
fn interfaces() {
	compare(include_str!("projects/interfaces.txt"));
}

#[test]
fn more() {
	compare(include_str!("projects/more.txt"));
}

#[test]
fn random() {
	compare(include_str!("projects/random.txt"));
}

fn compare(lines: &str) {
	let mut wrong = Vec::new();
	let lines = lines.lines().filter(|line| !line.starts_with('#'));
	for line in lines {
		let (answer, case) = line.split_once(' ').expect("a line without an answer");
		let modules: Vec<_> = case.trim_start().split(" ## ").map(module).collect();
		let files: Vec<_> = modules
			.iter()
			.map(|(name, code, kind)| File {
				name,
				code,
				kind: *kind,
			})
			.collect();
		let mut messages = Vec::new();
		for (report, file) in check_project(&files, &Surroundings::default(), NonZeroUsize::MIN)
			.iter()
			.zip(&files)
		{
			let errors = report.tree.as_ref().unwrap().errors();
			messages.extend(errors.iter().map(|error| error.kind.to_string()));
			let problems = &report.problems;
			messages.extend(problems.iter().map(|problem| problem.message(file.code)));
		}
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

/// The name, the code and the kind of a module.
fn module(text: &str) -> (&str, String, ModuleKind) {
	let (start, code) = text.split_once('|').expect("no kind");
	let (kind, name) = start.split_once(' ').expect("no name");
	let mut code = code.replace("\\n", "\n");
	let kind = match kind {
		"S" => ModuleKind::Standard,
		"C" | "I" => ModuleKind::Class,
		"P" => {
			code.insert_str(0, "Attribute VB_PredeclaredId = True\n");
			ModuleKind::Class
		}
		"D" => ModuleKind::Document,
		_ => panic!("unknown kind in {text:?}"),
	};
	(name, code, kind)
}
