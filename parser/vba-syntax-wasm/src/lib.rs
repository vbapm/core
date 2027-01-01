//! Checks the syntax of VBA code from JavaScript.
//!
//! JavaScript and WebAssembly only exchange numbers and bytes, so a check takes three calls:
//!
//! 1. `input(length)` gives the position where to write the code, in UTF-8.
//! 2. `check()` reads it and returns the length of the result.
//! 3. `output()` gives the position of the result, a list of mistakes in JSON.
//!
//! The tree is not given to JavaScript: copying it could take longer than building it.

use std::cell::RefCell;
use std::fmt::Write;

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

/// Checks the code and returns the length of the result, in bytes.
#[unsafe(no_mangle)]
pub extern "C" fn check() -> usize {
	let code = INPUT.take();
	OUTPUT.with_borrow_mut(|output| {
		*output = mistakes(&String::from_utf8_lossy(&code));
		output.len()
	})
}

/// The position of the result, until the next check.
#[unsafe(no_mangle)]
pub extern "C" fn output() -> *const u8 {
	OUTPUT.with_borrow(|output| output.as_ptr())
}

/// The mistakes in the code, in JSON. Lines and columns start at 1, and columns count UTF-16 units
/// as JavaScript and editors do.
pub fn mistakes(code: &str) -> String {
	let mut json = String::from("[");
	let Ok(tree) = vba_syntax::parse(code) else {
		// Only for more than 4 GB, which JavaScript cannot give
		return String::from("[]");
	};
	// The mistakes are in the order of the code, so nothing is counted twice
	let (mut line, mut column, mut position) = (1, 1, 0);
	for error in tree.errors() {
		let before = &code[position..error.start as usize];
		position = error.start as usize;
		let rest = match before.rfind('\n') {
			Some(last) => {
				line += before.matches('\n').count();
				column = 1;
				&before[last + 1..]
			}
			None => before,
		};
		column += rest.encode_utf16().count();
		let separator = if json.len() > 1 { "," } else { "" };
		// The names and messages are ours, and none has a quote or a backslash
		let _ = write!(
			json,
			"{separator}{{\"kind\":\"{}\",\"message\":\"{}\",\"line\":{line},\"column\":{column}}}",
			error.kind.name(),
			error.kind
		);
	}
	json.push(']');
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
