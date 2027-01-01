/// Declares the words and how they are written. The ones of the first list cannot be names.
macro_rules! keywords {
	(reserved { $($reserved:ident)* } others { $($other:ident)* }) => {
		/// A word that has a meaning in some statement.
		#[derive(Clone, Copy, Debug, PartialEq, Eq)]
		#[repr(u8)]
		pub(crate) enum Keyword {
			/// Any other name, or a token that is not a name.
			None,
			$($reserved,)*
			$($other,)*
		}

		const WORDS: &[(&str, Keyword)] = &[
			$((stringify!($reserved), Keyword::$reserved),)*
			$((stringify!($other), Keyword::$other),)*
		];

		const RESERVED: usize = [$(stringify!($reserved),)*].len();
	};
}

keywords! {
	// Checked in the editor: it does not accept them as names of variables or procedures.
	reserved {
		Abs AddressOf And Any Array As Attribute Boolean ByRef Byte ByVal Call Case CBool CByte CCur
		CDate CDbl CDec CDecl CInt CLng CLngLng CLngPtr Close Const CSng CStr Currency CVar CVErr
		Circle Date Debug Decimal Declare DefBool DefByte DefCur DefDate DefDbl DefInt DefLng
		DefLngLng DefLngPtr DefObj DefSng DefStr DefVar Dim Do DoEvents Double Each Else ElseIf Empty
		End EndIf Enum Eqv Erase Event Exit False Fix For Friend Function Get Global GoSub GoTo If
		Imp Implements In Input InputB Int Integer Is LBound Len LenB Let Like Local Lock Long
		LongLong LongPtr Loop LSet Me Mod New Next Not Nothing Null On Open Option Optional Or
		ParamArray Preserve Print Private PSet Public Put RaiseEvent ReDim Resume Return RSet Scale
		Seek Select Set Sgn Shared Single Spc Static Stop String Sub Tab Then To True Type TypeOf
		UBound Unlock Until Variant Wend While With WithEvents Write Xor
	}
	others {
		Access Alias Append Assert Base Begin BeginProperty Binary Class Compare Database EndProperty Error
		Explicit Go Lib Line Mid MidB Module Name Output Property PtrSafe Random Read ReadOnly Step Text
		Version Width
	}
}

const SLOTS: usize = 1024;

const LONGEST: usize = {
	let mut longest = 0;
	let mut index = 0;
	while index < WORDS.len() {
		if WORDS[index].0.len() > longest {
			longest = WORDS[index].0.len();
		}
		index += 1;
	}
	longest
};

/// A table to find a word without comparing it with all the others.
static TABLE: [u8; SLOTS] = {
	assert!(WORDS.len() < 255);
	let mut table = [0; SLOTS];
	let mut index = 0;
	while index < WORDS.len() {
		let mut slot = first_slot(WORDS[index].0.as_bytes());
		while table[slot] != 0 {
			slot = (slot + 1) % SLOTS;
		}
		table[slot] = index as u8 + 1;
		index += 1;
	}
	table
};

/// Where to look for a word of at least two bytes. The case of letters has no effect.
const fn first_slot(word: &[u8]) -> usize {
	let first = (word[0] | 0x20) as usize;
	let second = (word[1] | 0x20) as usize;
	let middle = (word[word.len() / 2] | 0x20) as usize;
	let last = (word[word.len() - 1] | 0x20) as usize;
	(first * 7 + second * 31 + middle * 59 + last * 131 + word.len() * 17) % SLOTS
}

impl Keyword {
	/// Finds the word that a name is, in any case.
	pub(crate) fn of(name: &str) -> Keyword {
		if name.len() < 2 || name.len() > LONGEST {
			return Keyword::None;
		}
		let mut slot = first_slot(name.as_bytes());
		loop {
			match TABLE[slot] {
				0 => return Keyword::None,
				found => {
					let (word, keyword) = WORDS[found as usize - 1];
					if word.eq_ignore_ascii_case(name) {
						return keyword;
					}
				}
			}
			slot = (slot + 1) % SLOTS;
		}
	}

	/// Whether the editor refuses it as a name.
	pub(crate) fn is_reserved(self) -> bool {
		self != Keyword::None && self as usize <= RESERVED
	}

	/// Whether it is the name of a type that is part of the language.
	pub(crate) fn is_type(self) -> bool {
		use Keyword::*;
		matches!(
			self,
			Boolean
				| Byte
				| Currency
				| Date
				| Decimal
				| Double
				| Integer
				| Long
				| LongLong
				| LongPtr
				| Single
				| String
				| Variant
		)
	}

	/// Whether it is a function that needs arguments. It can start an expression, such as
	/// `Len(a)`, but not a statement.
	pub(crate) fn is_function(self) -> bool {
		use Keyword::*;
		matches!(
			self,
			Abs | Array
				| CBool
				| CByte
				| CCur
				| CDate
				| CDbl
				| CDec
				| CInt
				| CLng
				| CLngLng
				| CLngPtr
				| CSng
				| CStr
				| CVar
				| CVErr
				| Fix
				| Input
				| InputB
				| Int
				| LBound
				| Len
				| LenB
				| Seek
				| Sgn
				| String
				| UBound
		)
	}
}

#[cfg(test)]
mod tests {
	use super::*;

	#[test]
	fn finds_every_word_in_any_case() {
		for &(word, keyword) in WORDS {
			assert_eq!(Keyword::of(word), keyword);
			assert_eq!(Keyword::of(&word.to_uppercase()), keyword);
			assert_eq!(Keyword::of(&word.to_lowercase()), keyword);
			assert_eq!(Keyword::of(&format!("{word}x")), Keyword::None);
		}
		assert_eq!(Keyword::of("é"), Keyword::None);
		assert!(Keyword::Xor.is_reserved() && !Keyword::Access.is_reserved());
		assert!(!Keyword::None.is_reserved());
	}
}
