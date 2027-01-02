//! The values of conditions such as `#If VBA7 And Win64 Then`.

use std::collections::HashMap;

use crate::tree::{NodeId, NodeKind, SyntaxTree, plain_name};

/// The names that `#If` can use without a `#Const` in the module. Names ignore case.
///
/// The default is Excel for Windows, 64 bits, and [`Constants::mac`] is the other system. As in Excel, the value of these constants is 1 and
/// not `True`, so `#If Not VBA7 Then` is active. A name without a value is 0.
#[derive(Clone, Debug)]
pub struct Constants {
	values: HashMap<String, Value>,
}

impl Default for Constants {
	fn default() -> Self {
		let mut constants = Constants {
			values: HashMap::new(),
		};
		for name in ["VBA6", "VBA7", "Win32", "Win64"] {
			constants.set(name, 1.0);
		}
		constants
	}
}

impl Constants {
	/// Excel for Mac, 2016 and later. What `Win32` is there is not certain, so it has no value.
	pub fn mac() -> Self {
		let mut constants = Constants {
			values: HashMap::new(),
		};
		for name in ["VBA6", "VBA7", "Win64", "Mac"] {
			constants.set(name, 1.0);
		}
		constants.set("MAC_OFFICE_VERSION", 16.0);
		constants
	}

	/// Gives a value to a name, such as one from the properties of the project.
	pub fn set(&mut self, name: &str, value: f64) -> &mut Self {
		self.values.insert(key(name), Value::Number(value));
		self
	}

	pub(crate) fn values(&self) -> HashMap<String, Value> {
		self.values.clone()
	}
}

pub(crate) fn key(name: &str) -> String {
	name.to_lowercase()
}

/// The value of a condition or a part of it. `True` is -1, as in VBA.
#[derive(Clone, Debug, PartialEq)]
pub(crate) enum Value {
	Number(f64),
	/// In units of 0.0001. It has more digits than a `Number` can hold.
	Currency(i64),
	Text(String),
}

impl Value {
	pub(crate) fn is_true(&self) -> bool {
		match self {
			Value::Number(number) => *number != 0.0,
			Value::Currency(units) => *units != 0,
			Value::Text(text) => text.eq_ignore_ascii_case("true"),
		}
	}

	fn number(&self) -> Option<f64> {
		match self {
			Value::Number(number) => Some(*number),
			Value::Currency(units) => Some(*units as f64 / UNITS),
			Value::Text(text) => text.trim().parse().ok(),
		}
	}
}

/// The units of `Currency` in 1.
const UNITS: f64 = 10_000.0;

/// How many operators inside each other are followed. Conditions have a few.
const DEEPEST: u32 = 100;

pub(crate) struct Evaluator<'a> {
	pub(crate) tree: &'a SyntaxTree,
	pub(crate) code: &'a str,
	pub(crate) constants: &'a HashMap<String, Value>,
}

impl Evaluator<'_> {
	/// The value of an expression, or nothing if it uses something that is not supported here.
	pub(crate) fn value(&self, id: NodeId) -> Option<Value> {
		self.inner(id, DEEPEST)
	}

	fn inner(&self, id: NodeId, depth: u32) -> Option<Value> {
		let depth = depth.checked_sub(1)?;
		let mut children = self.tree.children(id);
		let mut next = || self.inner(children.next()?, depth);
		let text = self.tree.text(id, self.code);
		if let Some(units) = text.strip_suffix('@').and_then(currency) {
			return Some(Value::Currency(units));
		}
		let number = match self.tree.node(id).kind {
			NodeKind::NameExpression => {
				let value = self.constants.get(&key(plain_name(text)));
				return Some(value.cloned().unwrap_or(Value::Number(0.0)));
			}
			NodeKind::StringLiteral => {
				let text = text.strip_prefix('"').unwrap_or(text);
				let text = text.strip_suffix('"').unwrap_or(text);
				return Some(Value::Text(text.replace("\"\"", "\"")));
			}
			NodeKind::ParenthesizedExpression => return next(),
			NodeKind::IndexExpression => return self.call(id, depth),
			NodeKind::Concatenation => {
				let (left, right) = (next()?, next()?);
				return Some(Value::Text(display(&left) + &display(&right)));
			}
			NodeKind::BooleanLiteral => truth(text.eq_ignore_ascii_case("true")),
			NodeKind::EmptyLiteral => 0.0,
			NodeKind::IntegerLiteral => integer(text)?,
			NodeKind::FloatLiteral => float(text)?,
			NodeKind::Negation => -next()?.number()?,
			NodeKind::UnaryPlus => next()?.number()?,
			NodeKind::Not => !bits(&next()?)? as f64,
			kind => operation(kind, &next()?, &next()?)?,
		};
		Some(Value::Number(number))
	}

	/// The functions that the language allows here and that are easy to know.
	fn call(&self, id: NodeId, depth: u32) -> Option<Value> {
		let mut children = self.tree.children(id);
		let name = self.tree.text(children.next()?, self.code);
		let argument = self.tree.children(children.next()?).next()?;
		let value = self.inner(argument, depth)?;
		let number = match name.to_ascii_lowercase().as_str() {
			"abs" => value.number()?.abs(),
			"cbool" => truth(value.is_true()),
			"cbyte" | "cint" | "clng" | "clnglng" | "clngptr" => value.number()?.round_ties_even(),
			"ccur" | "cdbl" | "csng" | "cvar" => value.number()?,
			"cstr" => return Some(Value::Text(display(&value))),
			"fix" => value.number()?.trunc(),
			"int" => value.number()?.floor(),
			"len" => display(&value).encode_utf16().count() as f64,
			"sgn" => {
				let number = value.number()?;
				if number == 0.0 { 0.0 } else { number.signum() }
			}
			_ => return None,
		};
		Some(Value::Number(number))
	}
}

fn operation(kind: NodeKind, left: &Value, right: &Value) -> Option<f64> {
	use NodeKind::*;
	Some(match kind {
		Equal | NotEqual | Less | LessEqual | Greater | GreaterEqual => {
			let order = compare(left, right)?;
			truth(match kind {
				Equal => order.is_eq(),
				NotEqual => order.is_ne(),
				Less => order.is_lt(),
				LessEqual => order.is_le(),
				Greater => order.is_gt(),
				_ => order.is_ge(),
			})
		}
		And => (bits(left)? & bits(right)?) as f64,
		Or => (bits(left)? | bits(right)?) as f64,
		Xor => (bits(left)? ^ bits(right)?) as f64,
		Eqv => !(bits(left)? ^ bits(right)?) as f64,
		Imp => (!bits(left)? | bits(right)?) as f64,
		IntegerDivision => bits(left)?.checked_div(bits(right)?)? as f64,
		Modulo => bits(left)?.checked_rem(bits(right)?)? as f64,
		_ => {
			let (left, right) = (left.number()?, right.number()?);
			match kind {
				Addition => left + right,
				Subtraction => left - right,
				Multiplication => left * right,
				Division => left / right,
				Exponentiation => left.powf(right),
				_ => return None,
			}
		}
	})
}

/// Excel ignores the case of letters here, even without `Option Compare Text`.
fn compare(left: &Value, right: &Value) -> Option<std::cmp::Ordering> {
	match (left, right) {
		(Value::Text(left), Value::Text(right)) => Some(key(left).cmp(&key(right))),
		(Value::Currency(left), Value::Currency(right)) => Some(left.cmp(right)),
		_ => left.number()?.partial_cmp(&right.number()?),
	}
}

fn truth(value: bool) -> f64 {
	if value { -1.0 } else { 0.0 }
}

fn bits(value: &Value) -> Option<i64> {
	let number = value.number()?.round_ties_even();
	(number.abs() < i64::MAX as f64).then_some(number as i64)
}

fn display(value: &Value) -> String {
	match value {
		Value::Number(number) => number.to_string(),
		Value::Currency(units) => (*units as f64 / UNITS).to_string(),
		Value::Text(text) => text.clone(),
	}
}

fn integer(text: &str) -> Option<f64> {
	let digits = text.trim_end_matches(['%', '&', '^']);
	let Some(rest) = digits.strip_prefix('&') else {
		return digits.parse().ok();
	};
	let (radix, digits) = match rest.as_bytes().first()? {
		b'h' | b'H' => (16, &rest[1..]),
		b'o' | b'O' => (8, &rest[1..]),
		_ => (8, rest),
	};
	let number = u64::from_str_radix(digits, radix).ok()?;
	// Up to 16 bits it is an `Integer`, so `&HFFFF` is -1. The same with 32 bits.
	let has_suffix = text.len() > digits.len() + 2;
	Some(match number {
		0x8000..=0xffff if !has_suffix => number as f64 - 65536.0,
		0x8000_0000..=0xffff_ffff => number as f64 - 4_294_967_296.0,
		_ => number as f64,
	})
}

/// The units in digits such as `1.25`. With more than 4 decimals, or an exponent, it is read as any
/// other number.
fn currency(digits: &str) -> Option<i64> {
	let (whole, decimals) = digits.split_once('.').unwrap_or((digits, ""));
	let is_number = !digits.is_empty()
		&& (whole.bytes().chain(decimals.bytes())).all(|byte| byte.is_ascii_digit());
	(is_number && decimals.len() <= 4)
		.then(|| format!("{whole}{decimals:0<4}").parse().ok())
		.flatten()
}

fn float(text: &str) -> Option<f64> {
	let digits = text.trim_end_matches(['!', '#', '@']);
	digits.replace(['d', 'D'], "e").parse().ok()
}
