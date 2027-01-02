//! Checks VBA code from JavaScript.
//!
//! JavaScript and WebAssembly only exchange numbers and bytes, so a check takes three calls:
//!
//! 1. `input(length)` gives the position where to write a project, in the form that
//!    [`project_mistakes`] describes.
//! 2. `check()` reads it and returns the length of the result.
//! 3. `output()` gives the position of the result, the mistakes in JSON.
//!
//! The tree is not given to JavaScript: copying it could take longer than building it.

mod mistakes;
mod project;

use std::cell::RefCell;

pub use project::project_mistakes;

thread_local! {
	static INPUT: RefCell<Vec<u8>> = const { RefCell::new(Vec::new()) };
	static OUTPUT: RefCell<String> = const { RefCell::new(String::new()) };
}

/// Prepares the memory for an input of this length, in bytes, and returns its position.
#[unsafe(no_mangle)]
pub extern "C" fn input(length: usize) -> *mut u8 {
	INPUT.with_borrow_mut(|input| {
		input.clear();
		input.resize(length, 0);
		input.as_mut_ptr()
	})
}

/// Checks the project and returns the length of the result, in bytes.
#[unsafe(no_mangle)]
pub extern "C" fn check() -> usize {
	let input = INPUT.take();
	OUTPUT.with_borrow_mut(|output| {
		*output = project_mistakes(&input);
		output.len()
	})
}

/// The position of the result, until the next check.
#[unsafe(no_mangle)]
pub extern "C" fn output() -> *const u8 {
	OUTPUT.with_borrow(|output| output.as_ptr())
}
