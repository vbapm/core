//! Compares the checks with what Excel 16.0 (build 20625, 64 bits) answers about code that uses the
//! libraries of a new workbook. The lines are like those of `cases.rs`.

use std::num::NonZeroUsize;

use vba_check::{File, ModuleKind, Surroundings, check_project};

#[test]
fn names() {
	compare(include_str!("library/names.txt"));
}

#[test]
fn arguments() {
	compare(include_str!("library/arguments.txt"));
}

#[test]
fn types() {
	compare(include_str!("library/types.txt"));
}

#[test]
fn values() {
	compare(include_str!("library/values.txt"));
}

#[test]
fn classes() {
	compare(include_str!("library/classes.txt"));
}

#[test]
fn events() {
	compare(include_str!("library/events.txt"));
}

fn compare(lines: &str) {
	let surroundings = Surroundings {
		libraries: &["VBA", "Excel", "stdole", "Office", "MSForms"],
		project_name: Some("VBAProject"),
		has_all_modules: true,
	};
	let mut wrong = Vec::new();
	for line in lines.lines().filter(|line| !line.starts_with('#')) {
		let (answer, case) = line.split_once(' ').expect("a line without an answer");
		let (kind, code) = case.trim_start().split_once('|').expect("no kind");
		let code = code.replace("\\n", "\n");
		// A new workbook has these modules
		let document = |name| File {
			name,
			code: "",
			kind: ModuleKind::Document,
		};
		let files = [
			File {
				name: if kind == "S" { "T" } else { "C" },
				code: &code,
				kind: match kind {
					"S" => ModuleKind::Standard,
					"C" => ModuleKind::Class,
					_ => panic!("unknown kind in {line:?}"),
				},
			},
			document("ThisWorkbook"),
			document("Sheet1"),
		];
		let report = &check_project(&files, &surroundings, NonZeroUsize::MIN)[0];
		let errors = report.tree.as_ref().unwrap().errors().iter();
		let mut messages: Vec<_> = errors.map(|error| error.kind.to_string()).collect();
		let problems = report.problems.iter();
		messages.extend(problems.map(|problem| problem.message(&code)));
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
