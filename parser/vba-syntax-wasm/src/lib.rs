//! Checks VBA code from JavaScript.
//!
//! JavaScript and WebAssembly only exchange numbers and bytes, so a check takes three calls:
//!
//! 1. `input(length)` gives the position where to write the code, in UTF-8.
//! 2. `check()` reads it and returns the length of the result.
//! 3. `output()` gives the position of the result, a list of mistakes in JSON.
//!
//! `check()` only needs the code of one file, and finds the mistakes in its syntax. `check_project()`
//! takes its place for a whole project: [`project_mistakes`] describes its input and its result.
//!
//! The tree is not given to JavaScript: copying it could take longer than building it.

mod mistakes;
mod project;

use std::cell::RefCell;

use mistakes::Mistakes;
pub use project::project_mistakes;

thread_local! {
	static INPUT: RefCell<Vec<u8>> = const { RefCell::new(Vec::new()) };
	static OUTPUT: RefCell<String> = const { RefCell::new(String::new()) };
}

/// Prepares the memory for code of this length, in bytes, and returns its position.
#[unsafe(no_mangle)]
pub extern "C" fn input(length: usize) -> *mut u8 {
	INPUT.with_borrow_mut(|input| {
		input.clear();
		input.resize(length, 0);
		input.as_mut_ptr()
	})
}

/// Checks the syntax of the code and returns the length of the result, in bytes.
#[unsafe(no_mangle)]
pub extern "C" fn check() -> usize {
	answer(|code| mistakes(&String::from_utf8_lossy(code)))
}

/// Checks a project and returns the length of the result, in bytes.
#[unsafe(no_mangle)]
pub extern "C" fn check_project() -> usize {
	answer(project_mistakes)
}

fn answer(check: impl Fn(&[u8]) -> String) -> usize {
	let input = INPUT.take();
	OUTPUT.with_borrow_mut(|output| {
		*output = check(&input);
		output.len()
	})
}

/// The position of the result, until the next check.
#[unsafe(no_mangle)]
pub extern "C" fn output() -> *const u8 {
	OUTPUT.with_borrow(|output| output.as_ptr())
}

/// The mistakes in the syntax of the code, in a list in JSON. Lines and columns start at 1, and columns
/// count UTF-16 units as JavaScript and editors do.
pub fn mistakes(code: &str) -> String {
	let mut json = String::new();
	let mut mistakes = Mistakes::new(&mut json, code);
	// It only fails for more than 4 GB, which JavaScript cannot give
	for error in vba_syntax::parse(code).unwrap_or_default().errors() {
		mistakes.add(error.kind.name(), &error.kind, error.start);
	}
	mistakes.finish();
	json
}

#[cfg(test)]
mod tests {
	use super::*;

	#[test]
	fn lines_and_columns() {
		assert_eq!(mistakes("Sub A()\r\nEnd Sub"), "[]");
		let code = "Sub A()\r\n  x = 1 + * 2\r\n  s = \"😊é\" + : y = (1\r\nEnd Sub";
		assert_eq!(
			mistakes(code),
			"[{\"kind\":\"expected\",\"message\":\"Expected an expression\",\"line\":2,\"column\":11},\
			 {\"kind\":\"expected\",\"message\":\"Expected an expression\",\"line\":3,\"column\":15},\
			 {\"kind\":\"expected\",\"message\":\"Expected `)`\",\"line\":3,\"column\":23}]"
		);
	}

	#[test]
	fn all_line_endings() {
		for end in ["\n", "\r\n", "\r"] {
			let code = ["Sub A()", "", "x = ", "y = (1", "End Sub"].join(end);
			assert_eq!(
				mistakes(&code),
				"[{\"kind\":\"expected\",\"message\":\"Expected an expression\",\"line\":3,\"column\":4},\
				 {\"kind\":\"expected\",\"message\":\"Expected `)`\",\"line\":4,\"column\":7}]",
				"{end:?}"
			);
		}
	}

	/// One mistake on each line, or all of them on the same line.
	#[test]
	fn many_mistakes_take_linear_time() {
		for (part, count) in [("x = \n", 100_000), ("x = :", 100_000)] {
			let code = format!("Sub A()\n{}End Sub", part.repeat(count));
			let json = mistakes(&code);
			assert_eq!(json.matches("kind").count(), count);
		}
	}
}
