use super::{Failed, Mark, Parsed, Parser, Word};
use crate::error::ErrorKind;
use crate::keyword::Keyword;
use crate::token::TokenKind;
use crate::tree::{NodeId, NodeKind};

/// How many expressions can be inside each other. Each level uses some of the stack.
const DEEPEST: u32 = 250;

/// How strongly an operator holds its values, from `Imp` to `^`.
mod strength {
	pub(super) const LOWEST: u8 = 1;
	pub(super) const COMPARISON: u8 = 7;
	pub(super) const POWER: u8 = 14;
}

/// What the arguments between parentheses are for.
#[derive(Clone, Copy, PartialEq, Eq)]
pub(super) enum Arguments {
	Call,
	/// `Input(1, #2)`
	Input,
	/// The bounds in `ReDim a(1 To 2)`
	Bounds,
	/// The arguments of `RaiseEvent`, which cannot have names
	Event,
}

/// The last part of what a statement starts with, such as `a.b(1)`.
#[derive(Clone, Copy, PartialEq, Eq)]
pub(super) enum Last {
	/// `Me`
	Me,
	/// A name or the name of a member
	Name(Keyword),
	/// `a!b`
	Dictionary,
	/// `a(1)`. Whether it can be a call with one value between parentheses, and the name before.
	Index { is_value: bool, name: Keyword },
}

impl Parser<'_> {
	pub(super) fn expression(&mut self) -> Parsed {
		self.binary(strength::LOWEST)
	}

	/// An expression whose operators hold at least as strongly as `lowest`.
	fn binary(&mut self, lowest: u8) -> Parsed {
		if self.depth == DEEPEST {
			return self.fail(ErrorKind::TooDeep);
		}
		self.depth += 1;
		let result = self.binary_inner(lowest);
		self.depth -= 1;
		result
	}

	fn binary_inner(&mut self, lowest: u8) -> Parsed {
		let mark = self.open();
		self.operand(lowest)?;
		while let Some((kind, strength)) = self.operator() {
			if strength < lowest {
				break;
			}
			self.bump_operator();
			self.binary(strength + 1)?;
			self.close(kind, mark);
		}
		Ok(())
	}

	fn operand(&mut self, lowest: u8) -> Parsed {
		let mark = self.open();
		let (kind, strength) = match (self.kind(), self.keyword()) {
			(TokenKind::Minus, _) => (NodeKind::Negation, lowest.max(strength::POWER)),
			(TokenKind::Plus, _) => (NodeKind::UnaryPlus, lowest.max(strength::POWER)),
			// The editor accepts it after any operator: `a = Not b = c`
			(_, Keyword::Not) => (NodeKind::Not, strength::COMPARISON),
			_ => return self.primary(),
		};
		self.bump_operator();
		self.binary(strength)?;
		self.close(kind, mark);
		Ok(())
	}

	/// The editor ignores a symbol after an operator that is a word: `a And&HFF` is `a And HFF`.
	fn bump_operator(&mut self) {
		let is_word = self.kind() == TokenKind::Name;
		self.bump();
		if is_word {
			self.eat(TokenKind::TypeSuffix);
		}
	}

	/// The operator at the current token.
	fn operator(&self) -> Option<(NodeKind, u8)> {
		use NodeKind::*;
		Some(match self.kind() {
			TokenKind::Caret => (Exponentiation, strength::POWER),
			TokenKind::TypeSuffix if self.is_power() => (Exponentiation, strength::POWER),
			TokenKind::Star => (Multiplication, 12),
			TokenKind::Slash => (Division, 12),
			TokenKind::Backslash => (IntegerDivision, 11),
			TokenKind::Plus => (Addition, 9),
			TokenKind::Minus => (Subtraction, 9),
			TokenKind::Ampersand => (Concatenation, 8),
			TokenKind::Equal => (Equal, strength::COMPARISON),
			TokenKind::NotEqual => (NotEqual, strength::COMPARISON),
			TokenKind::Less => (Less, strength::COMPARISON),
			TokenKind::LessEqual => (LessEqual, strength::COMPARISON),
			TokenKind::Greater => (Greater, strength::COMPARISON),
			TokenKind::GreaterEqual => (GreaterEqual, strength::COMPARISON),
			TokenKind::Name => match self.keyword() {
				Keyword::Mod => (Modulo, 10),
				Keyword::Like => (Like, strength::COMPARISON),
				Keyword::Is => (Is, strength::COMPARISON),
				Keyword::And => (And, 5),
				Keyword::Or => (Or, 4),
				Keyword::Xor => (Xor, 3),
				Keyword::Eqv => (Eqv, 2),
				Keyword::Imp => (Imp, strength::LOWEST),
				_ => return None,
			},
			_ => return None,
		})
	}

	/// Whether the `^` directly after a name is the operator. With 64 bits it is the symbol of
	/// `LongLong`, and the editor does not accept `a^2`. With 32 bits it is valid.
	fn is_power(&self) -> bool {
		self.kind() == TokenKind::TypeSuffix && self.token_text() == "^" && {
			let next = self.peek(1);
			match next.token.kind {
				TokenKind::Name => !next.keyword.is_reserved() || next.keyword.is_function(),
				TokenKind::Integer
				| TokenKind::Float
				| TokenKind::LeftParen
				| TokenKind::BracketedName => true,
				_ => false,
			}
		}
	}

	fn primary(&mut self) -> Parsed {
		let kind = match self.kind() {
			TokenKind::String => NodeKind::StringLiteral,
			TokenKind::Integer => return self.integer(),
			TokenKind::Float => NodeKind::FloatLiteral,
			TokenKind::Date => NodeKind::DateLiteral,
			TokenKind::LeftParen => {
				let mark = self.open();
				self.bump();
				self.expression()?;
				self.expect(TokenKind::RightParen, "`)`")?;
				self.close(NodeKind::ParenthesizedExpression, mark);
				return Ok(());
			}
			TokenKind::Name => match self.keyword() {
				Keyword::True | Keyword::False => NodeKind::BooleanLiteral,
				Keyword::Nothing => NodeKind::NothingLiteral,
				Keyword::Null => NodeKind::NullLiteral,
				Keyword::Empty => NodeKind::EmptyLiteral,
				Keyword::New => {
					let mark = self.open();
					self.bump();
					self.type_name()?;
					self.close(NodeKind::NewExpression, mark);
					return Ok(());
				}
				Keyword::TypeOf => return self.type_of(),
				_ => return self.reference().map(|_| ()),
			},
			TokenKind::BracketedName | TokenKind::Dot | TokenKind::Bang => {
				return self.reference().map(|_| ());
			}
			_ => return self.expected("an expression"),
		};
		self.leaf(kind);
		Ok(())
	}

	/// A whole number. In `2^3`, the tokenizer reads `2^` as a number of the type `LongLong`. With
	/// 32 bits it is a power, so the parser reads the next number too.
	fn integer(&mut self) -> Parsed {
		let mark = self.open();
		let has_caret = self.token_text().ends_with('^');
		self.leaf(NodeKind::IntegerLiteral);
		let next = self.word();
		let is_value = matches!(next.token.kind, TokenKind::Integer | TokenKind::Float)
			|| next.token.kind == TokenKind::LeftParen
			|| (next.token.kind == TokenKind::Name && !next.keyword.is_reserved());
		if has_caret && is_value {
			self.binary(strength::POWER + 1)?;
			self.close(NodeKind::Exponentiation, mark);
		}
		Ok(())
	}

	fn type_of(&mut self) -> Parsed {
		let mark = self.open();
		self.bump();
		self.reference()?;
		self.expect_word(Keyword::Is, "`Is`")?;
		if self.keyword().is_type() {
			return self.expected("the type of an object");
		}
		self.type_name()?;
		self.close(NodeKind::TypeOfExpression, mark);
		Ok(())
	}

	/// A name with its members and arguments, such as `a.b(1)!c`.
	pub(super) fn reference(&mut self) -> Parsed<NodeId> {
		let mark = self.open();
		let word = self.reference_start()?;
		let mut arguments = match word {
			Keyword::Input | Keyword::InputB => Arguments::Input,
			_ => Arguments::Call,
		};
		loop {
			if self.kind() == TokenKind::LeftParen {
				self.arguments_in_parentheses(arguments)?;
				self.close(NodeKind::IndexExpression, mark);
			} else if self.member(mark)?.is_none() {
				break;
			}
			arguments = Arguments::Call;
		}
		self.last_node()
	}

	/// The node that was just created.
	fn last_node(&self) -> Parsed<NodeId> {
		self.pending.last().copied().ok_or(Failed)
	}

	/// The first name of a reference in an expression.
	fn reference_start(&mut self) -> Parsed<Keyword> {
		let keyword = self.keyword();
		match self.kind() {
			TokenKind::Dot | TokenKind::Bang => {
				let mark = self.open();
				self.with_member(mark)?;
			}
			TokenKind::BracketedName => self.name_expression(),
			TokenKind::Name if keyword == Keyword::Me => self.leaf(NodeKind::MeExpression),
			TokenKind::Name if keyword.is_function() => {
				let after = usize::from(self.peek(1).token.kind == TokenKind::TypeSuffix);
				if self.peek(1 + after).token.kind != TokenKind::LeftParen {
					self.bump();
					return self.expected("`(`");
				}
				self.name_expression();
			}
			TokenKind::Name
				if !keyword.is_reserved()
					|| matches!(keyword, Keyword::Date | Keyword::DoEvents) =>
			{
				self.name_expression();
			}
			_ => return self.expected("an expression"),
		}
		Ok(keyword)
	}

	/// `.a` or `!a` in a `With` block.
	pub(super) fn with_member(&mut self, mark: Mark) -> Parsed<Keyword> {
		let kind = match self.kind() {
			TokenKind::Dot => NodeKind::WithMemberAccess,
			_ => NodeKind::WithDictionaryAccess,
		};
		self.bump();
		let keyword = self.member_name()?;
		self.close(kind, mark);
		Ok(keyword)
	}

	/// `.a` or `!a` after an object. The editor does not accept a space before the point, because
	/// `a .b` is a call of `a` with `.b`.
	pub(super) fn member(&mut self, mark: Mark) -> Parsed<Option<(NodeKind, Keyword)>> {
		let kind = match self.kind() {
			TokenKind::Dot => NodeKind::MemberAccess,
			TokenKind::Bang => NodeKind::DictionaryAccess,
			_ => return Ok(None),
		};
		if self.word().after_space {
			return Ok(None);
		}
		self.bump();
		let keyword = self.member_name()?;
		self.close(kind, mark);
		Ok(Some((kind, keyword)))
	}

	/// The name of a member, which can be any word.
	fn member_name(&mut self) -> Parsed<Keyword> {
		let keyword = self.keyword();
		if !matches!(self.kind(), TokenKind::Name | TokenKind::BracketedName) {
			return self.expected("the name of a member");
		}
		self.name_leaf(NodeKind::Name);
		Ok(keyword)
	}

	pub(super) fn name_expression(&mut self) {
		self.name_leaf(NodeKind::NameExpression);
	}

	/// A name with the symbol of its type.
	pub(super) fn name_leaf(&mut self, kind: NodeKind) {
		let mark = self.open();
		self.bump();
		if self.kind() == TokenKind::TypeSuffix && !self.is_power() {
			self.bump();
		}
		self.close(kind, mark);
	}

	pub(super) fn arguments_in_parentheses(&mut self, kind: Arguments) -> Parsed {
		let mark = self.open();
		self.bump();
		self.argument_items(kind)?;
		self.expect(TokenKind::RightParen, "`,` or `)`")?;
		self.close(NodeKind::ArgumentList, mark);
		Ok(())
	}

	/// The arguments of a call without parentheses.
	pub(super) fn arguments(&mut self) -> Parsed {
		let mark = self.open();
		self.argument_items(Arguments::Call)?;
		self.close(NodeKind::ArgumentList, mark);
		Ok(())
	}

	fn argument_items(&mut self, kind: Arguments) -> Parsed {
		let ends = |parser: &Self| parser.kind() == TokenKind::RightParen || parser.at_end();
		if ends(self) {
			return Ok(());
		}
		let mut has_named = false;
		loop {
			if self.kind() == TokenKind::Comma && kind != Arguments::Bounds {
				self.empty(NodeKind::OmittedArgument);
			} else {
				let is_named = self.peek(1).token.kind == TokenKind::ColonEqual;
				if has_named && !is_named {
					return self.expected("an argument with a name");
				}
				has_named |= is_named;
				self.argument(kind)?;
			}
			if !self.eat(TokenKind::Comma) {
				return Ok(());
			}
			if ends(self) {
				return self.expected("an argument");
			}
		}
	}

	fn argument(&mut self, kind: Arguments) -> Parsed {
		let mark = self.open();
		if self.peek(1).token.kind == TokenKind::ColonEqual && kind == Arguments::Call {
			self.member_name()?;
			self.bump();
			self.argument_value()?;
			self.close(NodeKind::NamedArgument, mark);
			return Ok(());
		}
		if kind == Arguments::Input && self.kind() == TokenKind::Hash {
			return self.file_number(true);
		}
		self.argument_value()?;
		if kind == Arguments::Bounds && self.eat_word(Keyword::To) {
			self.expression()?;
			self.close(NodeKind::Range, mark);
		}
		Ok(())
	}

	fn argument_value(&mut self) -> Parsed {
		let mark = self.open();
		match self.keyword() {
			Keyword::ByVal => {
				self.bump();
				self.expression()?;
				self.close(NodeKind::ByValArgument, mark);
				Ok(())
			}
			Keyword::AddressOf => {
				self.bump();
				let name = self.open();
				self.name_as(NodeKind::NameExpression)?;
				while self.member(name)?.is_some() {}
				self.close(NodeKind::AddressOf, mark);
				Ok(())
			}
			_ => self.expression(),
		}
	}

	/// What a statement starts with: a name with its members and arguments.
	///
	/// The parentheses in `a (1), 2` and `a (1) + 2` belong to the first argument of a call, but
	/// not in `a(1) = 2` and `a(1).b`. What follows them decides.
	pub(super) fn statement_target(&mut self) -> Parsed<Last> {
		let mark = self.open();
		let keyword = self.keyword();
		let mut last = match self.kind() {
			TokenKind::Dot | TokenKind::Bang => match self.kind() {
				TokenKind::Dot => Last::Name(self.with_member(mark)?),
				_ => {
					self.with_member(mark)?;
					Last::Dictionary
				}
			},
			TokenKind::Name if keyword == Keyword::Me => {
				self.leaf(NodeKind::MeExpression);
				Last::Me
			}
			TokenKind::BracketedName | TokenKind::Name => {
				let accepted = !keyword.is_reserved() || is_statement_name(keyword);
				if !accepted {
					return self.expected("a statement");
				}
				self.name_expression();
				Last::Name(keyword)
			}
			_ => return self.expected("a statement"),
		};
		loop {
			if self.kind() == TokenKind::LeftParen {
				let name = match last {
					Last::Name(name) => name,
					_ => Keyword::None,
				};
				let checkpoint = self.checkpoint();
				self.arguments_in_parentheses(Arguments::Call)?;
				if !self.continues_target(self.word()) {
					self.restore(checkpoint);
					return Ok(last);
				}
				let list = self.last_node()?;
				last = Last::Index {
					is_value: self.is_single_value(list) && !matches!(last, Last::Index { .. }),
					name,
				};
				self.close(NodeKind::IndexExpression, mark);
				continue;
			}
			if self.kind() == TokenKind::Dot
				&& self.peek(1).token.kind == TokenKind::Question
				&& !self.word().after_space
			{
				// The editor changes `Debug.?` to `Debug.Print`
				self.bump();
				self.leaf(NodeKind::Name);
				self.close(NodeKind::MemberAccess, mark);
				last = Last::Name(Keyword::Print);
				continue;
			}
			match self.member(mark)? {
				Some((NodeKind::DictionaryAccess, _)) => last = Last::Dictionary,
				Some((_, keyword)) => last = Last::Name(keyword),
				None => return Ok(last),
			}
		}
	}

	/// Whether what follows `a(1)` shows that the parentheses belong to `a`.
	fn continues_target(&self, next: Word) -> bool {
		match next.token.kind {
			TokenKind::Dot | TokenKind::Bang => !next.after_space,
			TokenKind::Equal | TokenKind::LeftParen => true,
			_ => self.at_end(),
		}
	}

	/// Whether a list has exactly one argument, without a name.
	fn is_single_value(&self, list: NodeId) -> bool {
		let mut children = self.tree.children(list);
		let Some(first) = children.next() else {
			return false;
		};
		let is_other = matches!(
			self.tree.node(first).kind,
			NodeKind::NamedArgument | NodeKind::OmittedArgument | NodeKind::AddressOf
		);
		!is_other && children.next().is_none()
	}
}

/// The words that are not accepted as the name of a variable, but that can start a call or an
/// assignment.
fn is_statement_name(keyword: Keyword) -> bool {
	use Keyword::*;
	matches!(
		keyword,
		CDec | Date | DoEvents | Debug | Circle | Scale | PSet
	)
}
