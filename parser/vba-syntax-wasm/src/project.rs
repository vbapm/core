use std::num::NonZeroUsize;

use vba_syntax::Constants;

use vba_check::{File, Library, ModuleKind, Report, Surroundings, check_project};

use crate::mistakes::Mistakes;

/// The mistakes in a project, in JSON: `{"libraries":[[...]],"files":[[...]]}`, with a list for each
/// library and each file, in the order of the input.
///
/// The input is a list of numbers, of 4 bytes and in little endian, and of texts in UTF-8, which start
/// with their length in bytes:
///
/// - 1 if the code is for a Mac, or 0
/// - 1 if the files have all the modules of the project, also the documents and the forms, or 0
/// - the name of the project, or nothing if it is not known
/// - the number of libraries, and the declaration file of each one, or nothing if it has none
/// - the number of files, and for each one its kind, its name and its code. The kinds are 0 for a
///   module, 1 for a class, 2 for a document and 3 for a form
///
/// A library with a mistake in its file is the same as one without a file.
///
/// # Panics
///
/// If the input has another form.
pub fn project_mistakes(input: &[u8]) -> String {
	let mut input = Input(input);
	let constants = match input.number() {
		0 => Constants::default(),
		_ => Constants::mac(),
	};
	let has_all_modules = input.number() != 0;
	let project_name = input.text();
	let library_codes = input.list(Input::text);
	let files = input.list(|input| File {
		kind: match input.number() {
			0 => ModuleKind::Standard,
			1 => ModuleKind::Class,
			2 => ModuleKind::Document,
			3 => ModuleKind::Form,
			other => panic!("{other} is not a kind of module"),
		},
		name: input.text(),
		code: input.text(),
	});
	assert!(input.0.is_empty(), "the input is too long");

	let mut json = String::from("{\"libraries\":[");
	let mut libraries = Vec::with_capacity(library_codes.len());
	for (index, code) in library_codes.into_iter().enumerate() {
		if index > 0 {
			json.push(',');
		}
		let mut mistakes = Mistakes::new(&mut json, code);
		libraries.push(match Library::new(code) {
			_ if code.is_empty() => None,
			Ok(library) => Some(library),
			Err(errors) => {
				for error in errors {
					mistakes.add(error.kind.name(), &error.kind, error.start);
				}
				None
			}
		});
		mistakes.finish();
	}
	let libraries: Vec<_> = libraries.iter().map(Option::as_ref).collect();
	let surroundings = Surroundings {
		libraries: &libraries,
		project_name: Some(project_name).filter(|name| !name.is_empty()),
		has_all_modules,
		constants: Some(&constants),
	};
	// WebAssembly has a single thread
	let reports = check_project(&files, &surroundings, NonZeroUsize::MIN);
	json.push_str("],\"files\":[");
	for (index, (file, report)) in files.iter().zip(reports).enumerate() {
		if index > 0 {
			json.push(',');
		}
		write_report(&mut json, file.code, &report);
	}
	json.push_str("]}");
	json
}

/// Writes the two kinds of mistakes of a file, in the order of the code.
fn write_report(json: &mut String, code: &str, report: &Report) {
	let errors = report.tree.as_ref().map_or(&[][..], |tree| tree.errors());
	let mut problems = report.problems.iter().peekable();
	let mut mistakes = Mistakes::new(json, code);
	for error in errors {
		while let Some(problem) = problems.next_if(|problem| problem.start < error.start) {
			mistakes.add(problem.kind.name(), &problem.message(code), problem.start);
		}
		mistakes.add(error.kind.name(), &error.kind, error.start);
	}
	for problem in problems {
		mistakes.add(problem.kind.name(), &problem.message(code), problem.start);
	}
	mistakes.finish();
}

/// What is left to read.
struct Input<'a>(&'a [u8]);

impl<'a> Input<'a> {
	fn number(&mut self) -> usize {
		let (bytes, rest) = self.0.split_first_chunk().expect("the input is too short");
		self.0 = rest;
		u32::from_le_bytes(*bytes) as usize
	}

	fn text(&mut self) -> &'a str {
		let length = self.number();
		let (text, rest) = (self.0.split_at_checked(length)).expect("the input is too short");
		self.0 = rest;
		std::str::from_utf8(text).expect("the input is not in UTF-8")
	}

	fn list<T>(&mut self, item: impl Fn(&mut Self) -> T) -> Vec<T> {
		(0..self.number()).map(|_| item(self)).collect()
	}
}

#[cfg(test)]
mod tests {
	use super::*;

	fn text(input: &mut Vec<u8>, text: &str) {
		input.extend((text.len() as u32).to_le_bytes());
		input.extend(text.as_bytes());
	}

	fn project(libraries: &[&str], files: &[(u32, &str, &str)]) -> Vec<u8> {
		let mut input = [0_u32, 1].map(u32::to_le_bytes).concat();
		text(&mut input, "VBAProject");
		input.extend((libraries.len() as u32).to_le_bytes());
		for code in libraries {
			text(&mut input, code);
		}
		input.extend((files.len() as u32).to_le_bytes());
		for (kind, name, code) in files {
			input.extend(kind.to_le_bytes());
			text(&mut input, name);
			text(&mut input, code);
		}
		input
	}

	const LIBRARY: &str = "Attribute VB_Name = \"L\"\nAttribute Lib_Closed = True\nModule M\n\
		Attribute Lib_Closed = True\nSub Known()\nEnd Module";

	#[test]
	fn both_kinds_in_the_order_of_the_code() {
		let code = "Option Explicit\nSub A()\nKnown\nGoTo é\nEnd Sub\nSub B()\nx = (1\nEnd Sub\n\
			Sub C()\nUnknown\nEnd Sub";
		assert_eq!(
			project_mistakes(&project(&[LIBRARY], &[(0, "M1", code), (1, "C1", "")])),
			"{\"libraries\":[[]],\"files\":[[\
			 {\"kind\":\"missing-label\",\"message\":\"The label `é` is not in this procedure\",\"line\":4,\"column\":6},\
			 {\"kind\":\"expected\",\"message\":\"Expected `)`\",\"line\":7,\"column\":7},\
			 {\"kind\":\"undeclared-procedure\",\"message\":\"There is no procedure or array named `Unknown`\",\"line\":10,\"column\":1}],[]]}"
		);
	}

	#[test]
	fn library_without_a_usable_file() {
		let files = [(0, "M1", "Sub A()\nUnknown\nEnd Sub")];
		let wrong = "Attribute VB_Name = \"W\"\nClass";
		let nothing = "{\"libraries\":[[],[]],\"files\":[[]]}";
		assert_eq!(project_mistakes(&project(&[LIBRARY, ""], &files)), nothing);
		let json = project_mistakes(&project(&[LIBRARY, wrong], &files));
		assert!(json.starts_with("{\"libraries\":[[],[{\"kind\":"), "{json}");
		assert!(
			json.ends_with("\"line\":2,\"column\":6}]],\"files\":[[]]}"),
			"{json}"
		);
	}

	#[test]
	fn code_for_a_mac() {
		let code = "#If Mac Then\nx\n#Else\n\ny\n#End If";
		let mut input = project(&[], &[(0, "M1", code)]);
		assert!(project_mistakes(&input).contains("\"line\":5,"));
		input[0] = 1;
		assert!(project_mistakes(&input).contains("\"line\":2,"));
	}

	#[test]
	fn all_line_endings() {
		for end in ["\n", "\r\n", "\r"] {
			let code = ["Sub A()", "", "x = ", "y = (1", "End Sub"].join(end);
			assert_eq!(
				project_mistakes(&project(&[], &[(0, "M1", &code)])),
				"{\"libraries\":[],\"files\":[[\
				 {\"kind\":\"expected\",\"message\":\"Expected an expression\",\"line\":3,\"column\":4},\
				 {\"kind\":\"expected\",\"message\":\"Expected `)`\",\"line\":4,\"column\":7}]]}",
				"{end:?}"
			);
		}
	}

	/// One mistake on each line, or all of them on the same line.
	#[test]
	fn many_mistakes_take_linear_time() {
		for (part, count) in [("x = \n", 100_000), ("x = :", 100_000)] {
			let code = format!("Sub A()\n{}End Sub", part.repeat(count));
			let json = project_mistakes(&project(&[], &[(0, "M1", &code)]));
			assert_eq!(json.matches("kind").count(), count);
		}
	}

	#[test]
	fn text_of_the_code_in_json() {
		let mut json = String::new();
		let mut mistakes = Mistakes::new(&mut json, "");
		mistakes.add("kind", &"[a\"\\\t😊]", 0);
		mistakes.finish();
		let message = "[a\\\"\\\\\\u0009😊]";
		let expected =
			format!("[{{\"kind\":\"kind\",\"message\":\"{message}\",\"line\":1,\"column\":1}}]");
		assert_eq!(json, expected);
	}

	#[test]
	#[should_panic(expected = "the input is too short")]
	fn incomplete_input() {
		let input = project(&[LIBRARY], &[]);
		project_mistakes(&input[..input.len() - 1]);
	}
}
