use std::hash::{Hash, Hasher};

/// A name in the code. Names that only differ by the case of their letters are the same, as in VBA.
#[derive(Clone, Copy, Debug)]
pub(crate) struct Name<'a>(pub(crate) &'a str);

impl PartialEq for Name<'_> {
	fn eq(&self, other: &Self) -> bool {
		if self.0.is_ascii() && other.0.is_ascii() {
			return self.0.eq_ignore_ascii_case(other.0);
		}
		let left = self.0.chars().flat_map(char::to_lowercase);
		left.eq(other.0.chars().flat_map(char::to_lowercase))
	}
}

impl Eq for Name<'_> {}

impl Hash for Name<'_> {
	fn hash<H: Hasher>(&self, state: &mut H) {
		if self.0.is_ascii() {
			for byte in self.0.bytes() {
				state.write_u8(byte.to_ascii_lowercase());
			}
			return;
		}
		let mut buffer = [0; 4];
		for letter in self.0.chars().flat_map(char::to_lowercase) {
			for byte in letter.encode_utf8(&mut buffer).bytes() {
				state.write_u8(byte);
			}
		}
	}
}
