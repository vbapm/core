//! Tells if the text between two `#` is a date (MS-VBAL 3.3.3). In `Print #1, #2/3/2026#`, the
//! first two are not a pair.

const MONTHS: [&str; 12] = [
	"january",
	"february",
	"march",
	"april",
	"may",
	"june",
	"july",
	"august",
	"september",
	"october",
	"november",
	"december",
];

pub(crate) fn is_date(text: &str) -> bool {
	let start = Reader {
		bytes: text.as_bytes(),
	}
	.trimmed();
	// Spaces can separate the parts of a date and also a date from a time, so a date can have two
	// or three parts before the time.
	start.time().is_some_and(Reader::is_empty)
		|| start.date(3).is_some_and(Reader::is_date_end)
		|| start.date(2).is_some_and(Reader::is_date_end)
}

#[derive(Clone, Copy)]
struct Reader<'a> {
	bytes: &'a [u8],
}

impl<'a> Reader<'a> {
	fn is_empty(self) -> bool {
		self.bytes.is_empty()
	}

	fn is_date_end(self) -> bool {
		self.is_empty()
			|| self
				.spaces()
				.is_some_and(|rest| rest.time().is_some_and(Reader::is_empty))
	}

	fn trimmed(self) -> Self {
		Reader {
			bytes: self.bytes.trim_ascii(),
		}
	}

	fn trim_start(self) -> Self {
		Reader {
			bytes: self.bytes.trim_ascii_start(),
		}
	}

	fn skip(self, count: usize) -> Self {
		Reader {
			bytes: &self.bytes[count..],
		}
	}

	fn spaces(self) -> Option<Self> {
		let rest = self.trim_start();
		(rest.bytes.len() < self.bytes.len()).then_some(rest)
	}

	fn number(self) -> Option<Self> {
		let count = self
			.bytes
			.iter()
			.take_while(|byte| byte.is_ascii_digit())
			.count();
		(count > 0).then(|| self.skip(count))
	}

	/// Three letters or more of a month in English, then a point or not.
	fn month(self) -> Option<Self> {
		let count = self
			.bytes
			.iter()
			.take_while(|byte| byte.is_ascii_alphabetic())
			.count();
		let word = &self.bytes[..count];
		let is_month = count >= 3
			&& MONTHS.iter().any(|month| {
				month
					.as_bytes()
					.get(..count)
					.is_some_and(|start| start.eq_ignore_ascii_case(word))
			});
		let rest = self.skip(count);
		is_month.then(|| {
			if rest.bytes.first() == Some(&b'.') {
				rest.skip(1)
			} else {
				rest
			}
		})
	}

	fn date(self, parts: usize) -> Option<Self> {
		let part = |reader: Self| reader.number().or_else(|| reader.month());
		let mut rest = part(self)?;
		for _ in 1..parts {
			rest = part(rest.date_separator()?)?;
		}
		Some(rest)
	}

	fn date_separator(self) -> Option<Self> {
		let rest = self.trim_start();
		match rest.bytes.first() {
			Some(b'/' | b'-' | b',') => Some(rest.skip(1).trim_start()),
			_ => self.spaces(),
		}
	}

	fn time(self) -> Option<Self> {
		let hour = self.number()?;
		let Some(minute) = hour.time_separator().and_then(Self::number) else {
			return hour.half_of_day();
		};
		let last = minute
			.time_separator()
			.and_then(Self::number)
			.unwrap_or(minute);
		Some(last.half_of_day().unwrap_or(last))
	}

	fn time_separator(self) -> Option<Self> {
		let rest = self.trim_start();
		matches!(rest.bytes.first(), Some(b':' | b'.')).then(|| rest.skip(1).trim_start())
	}

	/// `AM`, `PM`, `A` or `P`.
	fn half_of_day(self) -> Option<Self> {
		let rest = self.trim_start();
		if !matches!(rest.bytes.first(), Some(b'a' | b'A' | b'p' | b'P')) {
			return None;
		}
		let rest = rest.skip(1);
		Some(if matches!(rest.bytes.first(), Some(b'm' | b'M')) {
			rest.skip(1)
		} else {
			rest
		})
	}
}
