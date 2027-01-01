//! Compares the checks with what Excel 16.0 (build 20625, 64 bits) answers about code that uses the
//! libraries of a new workbook. The lines are like those of `cases.rs`.

mod files;

use std::num::NonZeroUsize;

use files::libraries;
use vba_check::{File, ModuleKind, Surroundings, check_project};

#[test]
fn names() {
	compare(include_str!("library/names.txt"), LIBRARIES);
}

#[test]
fn arguments() {
	compare(include_str!("library/arguments.txt"), LIBRARIES);
}

#[test]
fn types() {
	compare(include_str!("library/types.txt"), LIBRARIES);
}

#[test]
fn values() {
	compare(include_str!("library/values.txt"), LIBRARIES);
}

#[test]
fn classes() {
	compare(include_str!("library/classes.txt"), LIBRARIES);
}

#[test]
fn events() {
	compare(include_str!("library/events.txt"), LIBRARIES);
}

#[test]
fn aliases() {
	compare(include_str!("library/aliases.txt"), LIBRARIES);
}

#[test]
fn scripting() {
	let names = [LIBRARIES, &["Scripting"]].concat();
	compare(include_str!("library/scripting.txt"), &names);
}

/// The ones of a new workbook with a form.
const LIBRARIES: &[&str] = &["VBA", "Excel", "stdole", "Office", "MSForms"];

fn compare(lines: &str, names: &[&str]) {
	let surroundings = Surroundings {
		libraries: &libraries(names),
		project_name: Some("VBAProject"),
		has_all_modules: true,
		..Surroundings::default()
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

/// What is missing can have the same name as something in a library, and comes before it.
#[test]
fn hidden_names() {
	let check = |names: &[&str], has_all_modules, line: &str| {
		let code = format!("Sub P()\n{line}\nEnd Sub");
		let file = File {
			name: "T",
			code: &code,
			kind: ModuleKind::Standard,
		};
		let surroundings = Surroundings {
			libraries: &libraries(names),
			project_name: Some("VBAProject"),
			has_all_modules,
			..Surroundings::default()
		};
		let reports = check_project(&[file], &surroundings, NonZeroUsize::MIN);
		reports[0].problems.len()
	};
	for line in [
		"Dim a As Workbook\na.Activate 1",
		"Dim a As New Range",
		"b = Left(1, 2, 3, 4)",
		"b = Strings.Zzq",
	] {
		assert_eq!(check(&["VBA", "Excel"], true, line), 1, "{line}");
		assert_eq!(check(&["VBA", "Excel"], false, line), 0, "{line}");
		assert_eq!(check(&["Other", "VBA", "Excel"], true, line), 0, "{line}");
		// One that is after the others does not hide them
		assert_eq!(check(&["VBA", "Excel", "Other"], true, line), 1, "{line}");
	}
	// With the name of the library, it is certain
	let line = "Dim a As Excel.Workbook\na.Activate 1";
	assert_eq!(check(&["Other", "Excel"], false, line), 1);
}
