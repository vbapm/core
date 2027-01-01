//! Whether a parameter can get an argument, from their types.
//!
//! Only what Excel refuses in all cases is reported. It accepts most conversions, such as a `String`
//! for a `Long`, and looks at the value when the code runs.

use crate::library;
use crate::name::Name;
use crate::problem::ProblemKind;
use crate::project::{Project, Target};
use crate::symbols::{Array, Parameter, Shape, Symbol, Type};

/// A parameter that waits for its argument.
#[derive(Clone, Copy, Debug)]
pub(crate) struct Wanted<'a> {
	pub(crate) name: Name<'a>,
	shape: Shape<'a>,
	/// Whether the procedure can change the variable that it gets.
	can_change: bool,
	is_declare: bool,
	/// Whether the argument is in parentheses, so the parameter gets its value.
	in_parentheses: bool,
}

/// What is known about an argument.
#[derive(Clone, Copy, Debug)]
pub(crate) enum Given<'a> {
	/// A variable, an item of an array or a member of a `Type`. The procedure can change it.
	Variable(Shape<'a>),
	/// The result of a function or a property.
	Value(Shape<'a>),
	/// A number, a text or another value that is not an object.
	Constant,
	Nothing,
}

impl<'a> Wanted<'a> {
	/// Nothing is certain if the parameter accepts anything, or if its type is not known.
	pub(crate) fn new(parameter: &Parameter<'a>, is_declare: bool) -> Option<Self> {
		let shape = parameter.shape;
		let is_library = library::module(shape.home).is_some();
		let is_array = shape.array != Array::No;
		if parameter.is_list || (is_array && (is_library || is_declare)) {
			return None;
		}
		(!matches!(shape.ty, Type::Any | Type::Unknown)).then_some(Wanted {
			name: parameter.name,
			shape,
			can_change: parameter.by_value == Some(false) && !is_library,
			is_declare,
			in_parentheses: false,
		})
	}

	/// The same, for an argument in parentheses: `a (b)`
	pub(crate) fn in_parentheses(self) -> Self {
		Wanted {
			can_change: false,
			in_parentheses: true,
			..self
		}
	}

	/// What is wrong with an argument.
	pub(crate) fn refuses(&self, given: Given<'a>, project: &Project<'a>) -> Option<ProblemKind> {
		let wanted = project.resolve(self.shape.ty, self.shape.home);
		let (shape, is_variable) = match given {
			Given::Variable(shape) => (Some(shape), true),
			Given::Value(shape) => (Some(shape), false),
			Given::Constant | Given::Nothing => (None, false),
		};
		if is_unknown(wanted, self.shape) {
			return None;
		}
		// A text that is not a variable becomes an array of bytes, and so does a `Variant`
		let is_bytes = self.shape.array != Array::No && self.shape.ty == Type::Simple(Name("Byte"));
		if is_bytes && (!is_variable || self.in_parentheses) {
			let can_be_text = shape.is_none_or(|shape| {
				shape.array != Array::No
					|| matches!(shape.ty, Type::Variant)
					|| shape.ty == Type::Simple(Name("String"))
			});
			if can_be_text && (shape.is_some() || self.in_parentheses) {
				return None;
			}
		}
		let Some(shape) = shape else {
			let is_object = matches!(wanted, Target::Module(_) | Target::Object);
			let is_accepted = match given {
				Given::Nothing => is_object,
				_ => !is_object && !matches!(wanted, Target::Record(..)),
			};
			let is_any = matches!(wanted, Target::Variant);
			let is_wrong = self.shape.array != Array::No || !(is_accepted || is_any);
			return is_wrong.then_some(ProblemKind::ArgumentType);
		};
		let target = project.resolve(shape.ty, shape.home);
		if is_unknown(target, shape) {
			return None;
		}
		// It is the value of the default member
		if self.in_parentheses && matches!(target, Target::Module(_) | Target::Object) {
			return None;
		}
		let is_array = shape.array != Array::No;
		let is_wrong = if self.shape.array != Array::No {
			!is_array || !project.is_same_type(self.shape, shape)
		} else if is_array {
			// A `String` can get the bytes of an array
			!matches!(wanted, Target::Variant) && shape.ty != Type::Simple(Name("Byte"))
		} else {
			match (wanted, target) {
				(Target::Record(..), Target::Record(..)) => {
					!project.is_same_type(self.shape, shape)
				}
				(Target::Record(..), _) | (_, Target::Record(..)) => true,
				(Target::Variant, _) => return None,
				(_, Target::Variant) => {
					// The address of a `Variant` is only refused for a text in a `Declare`
					let is_text = self.shape.ty == Type::Simple(Name("String"));
					let is_wrong = is_variable && self.can_change && (!self.is_declare || is_text);
					return is_wrong.then_some(ProblemKind::ByRefType);
				}
				(Target::Module(_) | Target::Object, Target::Module(_) | Target::Object) => false,
				(Target::Module(_) | Target::Object, _) => true,
				(_, Target::Object) => is_variable && self.can_change,
				(_, Target::Module(id)) => {
					(is_variable && self.can_change)
						|| has_no_value(project.at(id).default_member, project)
				}
				_ if is_variable && self.can_change => {
					let is_wrong = !project.is_same_type(self.shape, shape);
					return is_wrong.then_some(ProblemKind::ByRefType);
				}
				_ => is_too_small(self.shape, shape, wanted),
			}
		};
		is_wrong.then_some(ProblemKind::ArgumentType)
	}
}

fn is_unknown(target: Target, shape: Shape) -> bool {
	match target {
		Target::Procedures | Target::Several | Target::Missing | Target::Unknown => true,
		// Another name for a type, from a library. An array of `LONG_PTR` can get an array of records
		Target::Simple(_) => !matches!(shape.ty, Type::Simple(_)),
		_ => false,
	}
}

/// Whether an object cannot be read as a number or a text, because its default member needs
/// arguments or is an object too. Without a default member, Excel looks for one when the code runs.
fn has_no_value(default: Option<Symbol>, project: &Project) -> bool {
	let read = match default {
		Some(Symbol::Property(property)) => property.read,
		Some(Symbol::Procedure(id)) => Some(id),
		_ => None,
	};
	read.is_some_and(|id| {
		let read = project.callable(id);
		let mut parameters = read.parameters.iter();
		parameters.any(|parameter| !parameter.is_optional && !parameter.is_list)
			|| matches!(
				project.resolve(read.result.ty, read.result.home),
				Target::Module(_)
			)
	})
}

/// Excel does not convert a `LongLong` to a smaller whole number.
fn is_too_small(wanted: Shape, given: Shape, target: Target) -> bool {
	given.ty == Type::Simple(Name("LongLong"))
		&& match wanted.ty {
			_ if matches!(target, Target::Enum(_)) => true,
			Type::Simple(name) => ["Byte", "Integer", "Long", "Currency"]
				.iter()
				.any(|small| Name(small) == name),
			_ => false,
		}
}
