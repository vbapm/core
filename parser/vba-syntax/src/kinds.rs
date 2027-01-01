/// Declares an enum whose values have a public name.
macro_rules! named_kinds {
	(
		$(#[$enum_doc:meta])*
		$enum:ident {
			$($(#[$doc:meta])* $kind:ident $name:literal,)*
		}
	) => {
		$(#[$enum_doc])*
		#[derive(Clone, Copy, Debug, PartialEq, Eq, Hash)]
		#[repr(u8)]
		pub enum $enum {
			$($(#[$doc])* $kind,)*
		}

		impl $enum {
			/// All the kinds.
			pub const ALL: &[$enum] = &[$($enum::$kind,)*];

			/// The name of the kind outside Rust. It does not change between versions, so files
			/// can refer to it.
			pub const fn name(self) -> &'static str {
				match self {
					$($enum::$kind => $name,)*
				}
			}
		}
	};
}

pub(crate) use named_kinds;
