use std::fmt::{Display, Write};

/// Writes the mistakes of one file in a JSON list. Lines and columns start at 1, and columns count
/// UTF-16 units as JavaScript and editors do.
pub(crate) struct Mistakes<'a> {
	json: &'a mut String,
	code: &'a str,
	is_first: bool,
	// The mistakes are in the order of the code, so nothing is counted twice
	line: usize,
	column: usize,
	position: usize,
}

impl<'a> Mistakes<'a> {
	pub(crate) fn new(json: &'a mut String, code: &'a str) -> Self {
		json.push('[');
		Mistakes {
			json,
			code,
			is_first: true,
			line: 1,
			column: 1,
			position: 0,
		}
	}

	/// Adds a mistake, which cannot be before the previous one.
	pub(crate) fn add(&mut self, kind: &str, message: &dyn Display, start: u32) {
		let end = start as usize;
		let mut line_start = self.position;
		let code = self.code.as_bytes();
		for index in self.position..end {
			// A line ends with CRLF, LF or only CR
			let is_end = match code[index] {
				b'\n' => true,
				b'\r' => code.get(index + 1) != Some(&b'\n'),
				_ => false,
			};
			if is_end {
				self.line += 1;
				self.column = 1;
				line_start = index + 1;
			}
		}
		self.column += self.code[line_start..end].encode_utf16().count();
		self.position = end;
		if !self.is_first {
			self.json.push(',');
		}
		self.is_first = false;
		// Writing in a string cannot fail
		let _ = write!(self.json, "{{\"kind\":\"{kind}\",\"message\":\"");
		let _ = write!(Escaped(self.json), "{message}");
		let _ = write!(
			self.json,
			"\",\"line\":{},\"column\":{}}}",
			self.line, self.column
		);
	}

	pub(crate) fn finish(self) {
		self.json.push(']');
	}
}

/// What is written here becomes the content of a JSON string.
struct Escaped<'a>(&'a mut String);

impl Write for Escaped<'_> {
	fn write_str(&mut self, text: &str) -> std::fmt::Result {
		for char in text.chars() {
			match char {
				'"' | '\\' => self.0.extend(['\\', char]),
				'\0'..' ' => write!(self.0, "\\u{:04x}", u32::from(char))?,
				_ => self.0.push(char),
			}
		}
		Ok(())
	}
}
