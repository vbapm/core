use super::{Parsed, Parser};
use crate::error::ErrorKind;
use crate::keyword::Keyword;
use crate::token::TokenKind;
use crate::tree::{BlockKind, NodeKind};

/// Where a type is written, which decides what is allowed.
#[derive(Clone, Copy, PartialEq, Eq)]
pub(super) enum TypeOf {
	Variable,
	Parameter,
	/// A parameter of `Declare`, which can be `Any`.
	DeclareParameter,
	/// The value of a function, which can be an array.
	Function,
	/// Only the types of the language.
	Constant,
}

/// What the parameters belong to.
#[derive(Clone, Copy, PartialEq, Eq)]
pub(super) enum Parameters {
	Procedure,
	/// `Property Let` or `Property Set`: the last one is the new value.
	Property,
	Declare,
	Event,
}

/// The words before a declaration, such as `Private Static`.
#[derive(Clone, Copy, Default)]
pub(super) struct Modifiers {
	/// How many there are.
	pub(super) count: usize,
	has_friend: bool,
	has_private: bool,
	has_static: bool,
	/// `Public`, `Private`, `Friend` or `Global`
	pub(super) has_scope: bool,
	/// Whether one is there twice, or two that exclude each other.
	has_conflict: bool,
}

impl Parser<'_> {
	/// Reads the words before a declaration without moving.
	pub(super) fn modifiers(&self) -> Modifiers {
		let mut modifiers = Modifiers::default();
		loop {
			match self.peek(modifiers.count).keyword {
				Keyword::Static => {
					modifiers.has_conflict |= modifiers.has_static;
					modifiers.has_static = true;
				}
				keyword @ (Keyword::Public
				| Keyword::Private
				| Keyword::Friend
				| Keyword::Global) => {
					modifiers.has_conflict |= modifiers.has_scope;
					modifiers.has_scope = true;
					modifiers.has_friend |= keyword == Keyword::Friend;
					modifiers.has_private |= keyword == Keyword::Private;
				}
				_ => return modifiers,
			}
			modifiers.count += 1;
		}
	}

	/// The kind of procedure that starts here, if it is one.
	pub(super) fn procedure_header(&self, modifiers: Modifiers) -> Option<BlockKind> {
		let after = self.peek(modifiers.count + 1);
		match self.peek(modifiers.count).keyword {
			Keyword::Sub => Some(BlockKind::Sub),
			Keyword::Function => Some(BlockKind::Function),
			Keyword::Property => match after.keyword {
				Keyword::Get => Some(BlockKind::PropertyGet),
				Keyword::Let => Some(BlockKind::PropertyLet),
				Keyword::Set => Some(BlockKind::PropertySet),
				_ => None,
			},
			_ => None,
		}
	}

	/// The first line of a procedure.
	pub(super) fn procedure_start(&mut self, kind: BlockKind, modifiers: Modifiers) -> Parsed {
		if modifiers.has_conflict {
			return self.expected("only one of `Public`, `Private` and `Friend`");
		}
		for _ in 0..modifiers.count {
			self.bump();
		}
		self.procedure_signature(kind)?;
		// The editor moves it to the start of the line
		self.eat_word(Keyword::Static);
		Ok(())
	}

	/// The first line of a procedure, after its modifiers.
	pub(super) fn procedure_signature(&mut self, kind: BlockKind) -> Parsed {
		self.bump();
		if !matches!(kind, BlockKind::Sub | BlockKind::Function) {
			self.bump();
		}
		let returns = matches!(kind, BlockKind::Function | BlockKind::PropertyGet);
		let has_suffix = self.name()?;
		// A library can have `Property Let Date$`
		let can_have_suffix = returns || (self.is_library && kind == BlockKind::PropertyLet);
		if has_suffix && !can_have_suffix {
			self.fail_here(ErrorKind::Unexpected);
			return Err(super::Failed);
		}
		if self.kind() == TokenKind::LeftParen {
			self.parameters(match kind {
				BlockKind::PropertyLet | BlockKind::PropertySet => Parameters::Property,
				_ => Parameters::Procedure,
			})?;
		} else if matches!(kind, BlockKind::PropertyLet | BlockKind::PropertySet) {
			return self.expected("`(`");
		}
		if returns && !has_suffix && self.keyword() == Keyword::As {
			self.as_clause(TypeOf::Function)?;
		}
		Ok(())
	}

	/// The name of something that cannot have the symbol of a type.
	pub(super) fn name_without_suffix(&mut self) -> Parsed {
		if self.name()? {
			self.fail_here(ErrorKind::Unexpected);
			return Err(super::Failed);
		}
		Ok(())
	}

	/// A name that is declared. Returns whether it has the symbol of a type.
	pub(super) fn name(&mut self) -> Parsed<bool> {
		self.name_as(NodeKind::Name)
	}

	pub(super) fn name_as(&mut self, kind: NodeKind) -> Parsed<bool> {
		let is_name = match self.kind() {
			TokenKind::Name if self.is_library => self.keyword() != Keyword::As,
			TokenKind::Name => !self.keyword().is_reserved(),
			TokenKind::BracketedName => true,
			_ => false,
		};
		if !is_name {
			return self.expected("a name");
		}
		self.name_leaf(kind);
		Ok(self.line[self.at.saturating_sub(1)].token.kind == TokenKind::TypeSuffix)
	}

	pub(super) fn parameters(&mut self, kind: Parameters) -> Parsed {
		let mark = self.open();
		self.bump();
		if self.kind() != TokenKind::RightParen {
			let mut has_optional = false;
			loop {
				let is_last = self.parameter(kind, &mut has_optional)?;
				if is_last || !self.eat(TokenKind::Comma) {
					break;
				}
			}
		}
		self.expect(TokenKind::RightParen, "`,` or `)`")?;
		self.close(NodeKind::ParameterList, mark);
		Ok(())
	}

	/// Returns whether it has to be the last one.
	fn parameter(&mut self, kind: Parameters, has_optional: &mut bool) -> Parsed<bool> {
		let mark = self.open();
		let (mut is_optional, mut is_by_value, mut is_by_reference) = (false, false, false);
		let mut is_array = false;
		loop {
			let flag = match self.keyword() {
				Keyword::Optional => &mut is_optional,
				Keyword::ByVal => &mut is_by_value,
				Keyword::ByRef => &mut is_by_reference,
				Keyword::ParamArray => &mut is_array,
				_ => break,
			};
			let is_repeated = std::mem::replace(flag, true);
			let has_conflict = (is_by_value && is_by_reference)
				|| (is_array && (is_optional || is_by_value || is_by_reference))
				|| (kind == Parameters::Event && (is_optional || is_array));
			if is_repeated || has_conflict {
				return self.expected("the name of a parameter");
			}
			self.bump();
		}
		let start = self.word().token;
		let has_suffix = self.name()?;
		if self.kind() == TokenKind::LeftParen {
			if is_by_value {
				return self.expected("no array after `ByVal`");
			}
			self.empty_bounds()?;
		} else if is_array {
			return self.expected("`()`");
		}
		if is_array && self.keyword() == Keyword::As && self.peek(1).keyword != Keyword::Variant {
			self.bump();
			return self.expected("`Variant`");
		}
		if !has_suffix && self.keyword() == Keyword::As {
			self.as_clause(match kind {
				Parameters::Declare => TypeOf::DeclareParameter,
				_ => TypeOf::Parameter,
			})?;
		}
		if is_optional && self.eat(TokenKind::Equal) {
			self.expression()?;
		}
		self.close(NodeKind::Parameter, mark);
		let is_value = kind == Parameters::Property && self.kind() == TokenKind::RightParen;
		if *has_optional && !is_optional && !is_array && !is_value {
			let kind = ErrorKind::Expected("`Optional`, like the parameter before");
			self.report(kind, start.start, start.end);
		}
		*has_optional |= is_optional;
		Ok(is_array)
	}

	/// `()` after the name of an array.
	pub(super) fn empty_bounds(&mut self) -> Parsed {
		let mark = self.open();
		self.bump();
		self.expect(TokenKind::RightParen, "`)`")?;
		self.close(NodeKind::ArrayBounds, mark);
		Ok(())
	}

	/// `As` and a type.
	pub(super) fn as_clause(&mut self, place: TypeOf) -> Parsed {
		let mark = self.open();
		self.bump();
		let keyword = self.keyword();
		if place == TypeOf::Variable && self.eat_word(Keyword::New) {
			self.type_name()?;
			self.close(NodeKind::AsClause, mark);
			return Ok(());
		}
		let can_be_any = place == TypeOf::DeclareParameter || self.is_library;
		if keyword == Keyword::Any && can_be_any {
			self.leaf(NodeKind::TypeName);
		} else if place == TypeOf::Constant && !keyword.is_type() {
			return self.expected("a type of the language, such as `Long`");
		} else {
			self.type_name()?;
		}
		let has_length = matches!(place, TypeOf::Variable | TypeOf::Constant);
		if keyword == Keyword::String && has_length && self.eat(TokenKind::Star) {
			match self.kind() {
				TokenKind::Integer => self.leaf(NodeKind::IntegerLiteral),
				_ => {
					self.name_as(NodeKind::NameExpression)?;
				}
			}
		}
		if place == TypeOf::Function && self.eat(TokenKind::LeftParen) {
			self.expect(TokenKind::RightParen, "`)`")?;
		}
		self.close(NodeKind::AsClause, mark);
		Ok(())
	}

	/// The name of a type, such as `Long` or `Excel.Range`.
	pub(super) fn type_name(&mut self) -> Parsed {
		let mark = self.open();
		if self.keyword().is_type() {
			self.leaf(NodeKind::TypeName);
			return Ok(());
		}
		let is_name = self.kind() == TokenKind::BracketedName
			|| (self.kind() == TokenKind::Name && !self.keyword().is_reserved());
		if !is_name {
			return self.expected("a type");
		}
		self.leaf(NodeKind::Name);
		while self.kind() == TokenKind::Dot {
			self.bump();
			if !matches!(self.kind(), TokenKind::Name | TokenKind::BracketedName) {
				return self.expected("the name of a type");
			}
			self.leaf(NodeKind::Name);
		}
		self.close(NodeKind::TypeName, mark);
		Ok(())
	}

	/// The variables after `Dim`, `Private` and the others.
	pub(super) fn variables(&mut self) -> Parsed {
		self.eat_word(Keyword::Shared);
		loop {
			let mark = self.open();
			let has_events = self.eat_word(Keyword::WithEvents);
			let has_suffix = self.name()?;
			if self.kind() == TokenKind::LeftParen && !has_events {
				self.bounds()?;
			}
			if has_events && self.keyword() != Keyword::As {
				return self.expected("`As`");
			}
			if !has_suffix && self.keyword() == Keyword::As {
				if has_events && self.peek(1).keyword == Keyword::New {
					self.bump();
					return self.expected("a type, without `New`");
				}
				self.as_clause(TypeOf::Variable)?;
			}
			self.close(NodeKind::Variable, mark);
			if !self.eat(TokenKind::Comma) {
				return Ok(());
			}
		}
	}

	/// `(1 To 2, 3)` after a variable. Nothing between the parentheses is allowed.
	fn bounds(&mut self) -> Parsed {
		let mark = self.open();
		self.bump();
		if self.kind() != TokenKind::RightParen {
			loop {
				let range = self.open();
				self.expression()?;
				if self.eat_word(Keyword::To) {
					self.expression()?;
					self.close(NodeKind::Range, range);
				}
				if !self.eat(TokenKind::Comma) {
					break;
				}
			}
		}
		self.expect(TokenKind::RightParen, "`,` or `)`")?;
		self.close(NodeKind::ArrayBounds, mark);
		Ok(())
	}

	/// The variables after `ReDim`.
	pub(super) fn redim_variables(&mut self) -> Parsed {
		self.eat_word(Keyword::Preserve);
		loop {
			let mark = self.open();
			self.redim_target()?;
			if self.keyword() == Keyword::As {
				self.as_clause(TypeOf::Variable)?;
			}
			self.close(NodeKind::ReDimVariable, mark);
			if !self.eat(TokenKind::Comma) {
				return Ok(());
			}
		}
	}

	/// The constants after `Const`.
	pub(super) fn constants(&mut self) -> Parsed {
		loop {
			let mark = self.open();
			let has_suffix = self.name()?;
			if !has_suffix && self.keyword() == Keyword::As {
				self.as_clause(TypeOf::Constant)?;
			}
			// A library can have constants whose value is not known
			if !self.is_library || self.kind() == TokenKind::Equal {
				self.expect(TokenKind::Equal, "`=`")?;
				self.expression()?;
			}
			self.close(NodeKind::Constant, mark);
			if !self.eat(TokenKind::Comma) {
				return Ok(());
			}
		}
	}

	/// `Declare`, after its modifiers.
	pub(super) fn declare(&mut self) -> Parsed {
		self.bump();
		self.eat_word(Keyword::PtrSafe);
		let is_function = self.eat_word(Keyword::Function);
		if !is_function {
			self.expect_word(Keyword::Sub, "`Sub` or `Function`")?;
		}
		let has_suffix = self.name()?;
		self.eat_word(Keyword::CDecl);
		self.expect_word(Keyword::Lib, "`Lib`")?;
		self.string()?;
		if self.eat_word(Keyword::Alias) {
			self.string()?;
		}
		if self.kind() == TokenKind::LeftParen {
			self.parameters(Parameters::Declare)?;
		}
		if is_function && !has_suffix && self.keyword() == Keyword::As {
			self.as_clause(TypeOf::Function)?;
		}
		Ok(())
	}

	fn string(&mut self) -> Parsed {
		if self.kind() != TokenKind::String {
			return self.expected("a string");
		}
		self.leaf(NodeKind::StringLiteral);
		Ok(())
	}

	/// `Event`, after its modifiers.
	pub(super) fn event(&mut self) -> Parsed {
		self.bump();
		self.name()?;
		if self.kind() == TokenKind::LeftParen {
			self.parameters(Parameters::Event)?;
		}
		Ok(())
	}

	/// The words that the declaration cannot have before it.
	pub(super) fn check_modifiers(&mut self, modifiers: Modifiers, keyword: Keyword) -> Parsed {
		let is_wrong = modifiers.has_conflict
			|| match keyword {
				Keyword::Event if modifiers.has_private => true,
				Keyword::Const
				| Keyword::Declare
				| Keyword::Event
				| Keyword::Type
				| Keyword::Enum => modifiers.has_static || modifiers.has_friend,
				_ => modifiers.count > 1 || modifiers.has_friend,
			};
		if is_wrong {
			return self.expected("another word before this declaration");
		}
		for _ in 0..modifiers.count {
			self.bump();
		}
		Ok(())
	}

	/// `Option` and what follows.
	pub(super) fn option(&mut self) -> Parsed {
		self.bump();
		match self.keyword() {
			Keyword::Explicit => self.bump(),
			Keyword::Base => {
				self.bump();
				if !matches!(self.token_text(), "0" | "1") {
					return self.expected("`0` or `1`");
				}
				self.bump();
			}
			Keyword::Compare => {
				self.bump();
				// `Database` is only for Access
				let is_known = matches!(
					self.keyword(),
					Keyword::Binary | Keyword::Text | Keyword::Database
				);
				if !is_known {
					return self.expected("`Binary` or `Text`");
				}
				self.bump();
			}
			Keyword::Private => {
				self.bump();
				self.expect_word(Keyword::Module, "`Module`")?;
			}
			_ => return self.expected("`Explicit`, `Base`, `Compare` or `Private Module`"),
		}
		Ok(())
	}

	/// `DefInt A-Z, B`
	pub(super) fn def_type(&mut self) -> Parsed {
		self.bump();
		loop {
			self.letter()?;
			if self.eat(TokenKind::Minus) {
				self.letter()?;
			}
			if !self.eat(TokenKind::Comma) {
				return Ok(());
			}
		}
	}

	fn letter(&mut self) -> Parsed {
		if self.kind() != TokenKind::Name || self.token_text().chars().count() != 1 {
			return self.expected("a letter");
		}
		self.bump();
		Ok(())
	}

	/// `Attribute Value.VB_UserMemId = 0`. Only files have it: the editor hides these lines.
	pub(super) fn attribute(&mut self) -> Parsed {
		self.bump();
		loop {
			if !matches!(self.kind(), TokenKind::Name | TokenKind::BracketedName) {
				return self.expected("a name");
			}
			self.leaf(NodeKind::Name);
			if !self.eat(TokenKind::Dot) {
				break;
			}
		}
		self.expect(TokenKind::Equal, "`=`")?;
		loop {
			self.expression()?;
			if !self.eat(TokenKind::Comma) {
				return Ok(());
			}
		}
	}

	/// A line in `Type`. Its name can be any word.
	pub(super) fn type_member(&mut self) -> Parsed {
		if !matches!(self.kind(), TokenKind::Name | TokenKind::BracketedName) {
			return self.expected("a name");
		}
		self.name_leaf(NodeKind::Name);
		if self.kind() == TokenKind::LeftParen {
			self.bounds()?;
		}
		if self.keyword() != Keyword::As {
			return self.expected("`As`");
		}
		self.as_clause(TypeOf::Variable)
	}

	/// A line in `Enum`.
	pub(super) fn enum_member(&mut self) -> Parsed {
		if self.keyword() == Keyword::Date {
			self.name_leaf(NodeKind::Name);
		} else {
			self.name()?;
		}
		if self.eat(TokenKind::Equal) {
			self.expression()?;
		}
		Ok(())
	}
}
