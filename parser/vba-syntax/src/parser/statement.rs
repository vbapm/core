use super::expression::{Arguments, Last};
use super::{Failed, Mark, Parsed, Parser};
use crate::error::ErrorKind;
use crate::keyword::Keyword;
use crate::token::{Token, TokenKind};
use crate::tree::{BlockId, BlockKind, NodeId, NodeKind};

/// Where a statement is allowed.
#[derive(Clone, Copy, PartialEq, Eq)]
enum Place {
	Module,
	Procedure,
	Anywhere,
}

impl Parser<'_> {
	/// All the statements of a line.
	pub(super) fn statements(&mut self) {
		self.after_then = false;
		self.is_first = true;
		if self.procedure().is_some() {
			self.labels();
		}
		loop {
			while self.eat(TokenKind::Colon) {
				self.after_then = false;
			}
			if self.kind() == TokenKind::Newline {
				break;
			}
			self.statement();
			self.is_first = false;
		}
		self.end_single_line_ifs();
	}

	/// The number and the label at the start of a line.
	fn labels(&mut self) {
		if self.kind() == TokenKind::Integer {
			let mark = self.open();
			self.bump();
			let has_colon = self.eat(TokenKind::Colon);
			self.close_statement(NodeKind::Label, mark, self.block);
			if has_colon {
				return;
			}
		}
		let is_name = match self.kind() {
			TokenKind::Name => !self.keyword().is_reserved(),
			TokenKind::BracketedName => true,
			_ => false,
		};
		if is_name && self.peek(1).token.kind == TokenKind::Colon {
			let mark = self.open();
			self.name_leaf(NodeKind::Name);
			self.bump();
			self.close_statement(NodeKind::Label, mark, self.block);
		}
	}

	fn statement(&mut self) {
		let mark = self.open();
		let mut block = self.block;
		self.continues = false;
		let (kind, result) = if self.is_library {
			self.library_statement(&mut block)
		} else {
			self.any_statement(&mut block)
		};
		self.after_then = self.continues;
		let is_complete = result.is_ok() && (self.continues || self.at_end());
		if !is_complete {
			if result.is_ok() {
				let _: Parsed = self.unexpected();
			}
			self.skip_statement(kind);
		}
		self.close_statement(kind, mark, block);
	}

	/// After a mistake, goes to the next statement of the line.
	fn skip_statement(&mut self, kind: NodeKind) {
		// Text without a meaning can contain anything
		let is_unknown = kind == NodeKind::UnknownStatement;
		loop {
			match self.kind() {
				TokenKind::Newline => return,
				TokenKind::Colon if !is_unknown => return,
				_ if self.keyword() == Keyword::Else && self.single_line_ifs > 0 => return,
				_ => self.bump(),
			}
		}
	}

	/// Reads a statement. `block` is the block it is in, to change for the lines that continue or
	/// close one.
	fn any_statement(&mut self, block: &mut Option<BlockId>) -> (NodeKind, Parsed) {
		let modifiers = self.modifiers();
		if let Some(kind) = self.procedure_header(modifiers) {
			// In `Type`, a member can have any name, such as `Sub As Long`
			let next = self.peek(modifiers.count + 1);
			let is_member = matches!(self.block_kind(), Some(BlockKind::Type | BlockKind::Enum))
				&& (next.token.kind != TokenKind::Name || next.keyword == Keyword::As);
			if !is_member {
				return self.procedure_statement(kind, block);
			}
		}
		if self.after_then && self.kind() == TokenKind::Integer {
			self.label_reference(true).ok();
			return (NodeKind::GotoStatement, Ok(()));
		}
		let ends_block = matches!(self.keyword(), Keyword::End | Keyword::EndIf)
			&& self.peek(1).token.kind == TokenKind::Name
			&& self.peek(1).keyword != Keyword::As;
		match self.block_kind() {
			Some(BlockKind::Type) if !ends_block => {
				return (NodeKind::TypeMember, self.type_member());
			}
			Some(BlockKind::Enum) if !ends_block => {
				return (NodeKind::EnumMember, self.enum_member());
			}
			_ => {}
		}
		let keyword = self.peek(modifiers.count).keyword;
		let (kind, place) = match keyword {
			Keyword::Const => (NodeKind::ConstDeclaration, Place::Anywhere),
			Keyword::Declare => (NodeKind::DeclareStatement, Place::Module),
			Keyword::Type => (NodeKind::TypeDeclaration, Place::Module),
			Keyword::Enum => (NodeKind::EnumDeclaration, Place::Module),
			Keyword::Event => (NodeKind::EventDeclaration, Place::Module),
			_ if modifiers.count > 0 => (NodeKind::VariableDeclaration, Place::Anywhere),
			Keyword::Dim => (NodeKind::VariableDeclaration, Place::Anywhere),
			Keyword::Option => (NodeKind::OptionDirective, Place::Module),
			Keyword::Implements => (NodeKind::ImplementsDirective, Place::Module),
			Keyword::Attribute => (NodeKind::Attribute, Place::Anywhere),
			Keyword::DefBool
			| Keyword::DefByte
			| Keyword::DefCur
			| Keyword::DefDate
			| Keyword::DefDbl
			| Keyword::DefInt
			| Keyword::DefLng
			| Keyword::DefLngLng
			| Keyword::DefLngPtr
			| Keyword::DefObj
			| Keyword::DefSng
			| Keyword::DefStr
			| Keyword::DefVar => (NodeKind::DefDirective, Place::Module),
			_ => (NodeKind::UnknownStatement, Place::Procedure),
		};
		let in_procedure = self.procedure().is_some();
		if place == Place::Procedure {
			if !in_procedure {
				return self.outside_procedure(block);
			}
			return self.procedure_code(block);
		}
		let has_scope = modifiers.has_scope || self.peek(1).keyword == Keyword::WithEvents;
		if in_procedure && (place == Place::Module || has_scope) {
			let word = self.word().token;
			self.report(ErrorKind::InsideProcedure, word.start, word.end);
		} else if !in_procedure && kind != NodeKind::Attribute {
			self.reported_outside = false;
			if self.has_procedure && self.is_active {
				let word = self.word().token;
				self.report(ErrorKind::AfterProcedure, word.start, word.end);
			}
		}
		if self.after_then && keyword == Keyword::Dim {
			return (kind, self.expected("a statement that is not a declaration"));
		}
		(kind, self.declaration(kind, keyword))
	}

	fn declaration(&mut self, kind: NodeKind, keyword: Keyword) -> Parsed {
		let modifiers = self.modifiers();
		let opened = match kind {
			NodeKind::TypeDeclaration => Some(BlockKind::Type),
			NodeKind::EnumDeclaration => Some(BlockKind::Enum),
			_ => None,
		};
		if let Some(block) = opened {
			self.open_block(block);
		}
		self.check_modifiers(modifiers, keyword)?;
		match kind {
			NodeKind::VariableDeclaration => {
				if modifiers.count == 0 {
					self.bump();
				}
				self.variables()
			}
			NodeKind::ConstDeclaration => {
				self.bump();
				self.constants()
			}
			NodeKind::DeclareStatement => self.declare(),
			NodeKind::EventDeclaration => self.event(),
			NodeKind::TypeDeclaration | NodeKind::EnumDeclaration => {
				self.bump();
				self.name_without_suffix()
			}
			NodeKind::OptionDirective => self.option(),
			NodeKind::ImplementsDirective => {
				self.bump();
				self.type_name()
			}
			NodeKind::Attribute => self.attribute(),
			_ => self.def_type(),
		}
	}

	fn procedure_statement(
		&mut self,
		kind: BlockKind,
		block: &mut Option<BlockId>,
	) -> (NodeKind, Parsed) {
		// The blocks inside are also open, but only because of the same mistake
		if let Some(id) = self.procedure() {
			while self.block.is_some_and(|open| open != id) {
				self.end_unclosed();
			}
		}
		self.close_blocks(None);
		self.reported_outside = false;
		*block = None;
		let modifiers = self.modifiers();
		let node = match kind {
			BlockKind::Sub => NodeKind::SubDeclaration,
			BlockKind::Function => NodeKind::FunctionDeclaration,
			BlockKind::PropertyGet => NodeKind::PropertyGetDeclaration,
			BlockKind::PropertyLet => NodeKind::PropertyLetDeclaration,
			_ => NodeKind::PropertySetDeclaration,
		};
		self.open_block(kind);
		(node, self.procedure_start(kind, modifiers))
	}

	/// Text between procedures that is not a declaration. Only the first line is reported, since
	/// the others usually have the same cause.
	fn outside_procedure(&mut self, block: &mut Option<BlockId>) -> (NodeKind, Parsed) {
		if matches!(self.keyword(), Keyword::End | Keyword::EndIf) {
			return self.end(block);
		}
		if self.reported_outside {
			return (NodeKind::UnknownStatement, Err(Failed));
		}
		self.reported_outside |= self.is_active;
		let result = self.fail(ErrorKind::OutsideProcedure);
		(NodeKind::UnknownStatement, result)
	}

	/// The statements of a procedure that are not declarations.
	fn procedure_code(&mut self, block: &mut Option<BlockId>) -> (NodeKind, Parsed) {
		let keyword = self.keyword();
		let is_clause = matches!(keyword, Keyword::Case | Keyword::End | Keyword::EndIf);
		if !is_clause && self.is_before_case() {
			let token = self.word().token;
			self.report(ErrorKind::BeforeCase, token.start, token.end);
		}
		let next = self.peek(1);
		match keyword {
			Keyword::If => self.if_statement(),
			Keyword::ElseIf => (NodeKind::ElseIfClause, self.else_if(block)),
			Keyword::Else => (NodeKind::ElseClause, self.else_clause(block)),
			Keyword::Select => (NodeKind::SelectCaseStatement, self.select_case()),
			Keyword::Case => self.case(block),
			Keyword::For => self.for_statement(),
			Keyword::Next => {
				*block =
					self.find_block(|kind| matches!(kind, BlockKind::For | BlockKind::ForEach));
				(NodeKind::NextClause, self.next_clause())
			}
			Keyword::Do => (NodeKind::DoStatement, self.do_statement()),
			Keyword::Loop => (NodeKind::LoopClause, self.loop_clause(block)),
			Keyword::While => {
				self.bump();
				let result = self.expression();
				self.open_block(BlockKind::While);
				(NodeKind::WhileStatement, result)
			}
			Keyword::Wend => {
				self.bump();
				let closed = self.end_block_of(|kind| kind == BlockKind::While, "Wend");
				(NodeKind::WendClause, closed.map(|id| *block = Some(id)))
			}
			Keyword::With => {
				self.bump();
				let result = self.expression();
				self.open_block(BlockKind::With);
				(NodeKind::WithStatement, result)
			}
			Keyword::End | Keyword::EndIf => self.end(block),
			Keyword::Exit => (NodeKind::ExitStatement, self.exit()),
			Keyword::GoTo => (NodeKind::GotoStatement, self.jump()),
			Keyword::GoSub => (NodeKind::GosubStatement, self.jump()),
			Keyword::Go if next.keyword == Keyword::To => {
				self.bump();
				(NodeKind::GotoStatement, self.jump())
			}
			Keyword::Go if next.keyword == Keyword::Sub => {
				self.bump();
				(NodeKind::GosubStatement, self.jump())
			}
			Keyword::On => self.on(),
			Keyword::Resume => (NodeKind::ResumeStatement, self.resume()),
			Keyword::Return => self.alone(NodeKind::ReturnStatement),
			Keyword::Stop => self.alone(NodeKind::StopStatement),
			Keyword::Error if self.is_statement_word(next.token.kind) => {
				self.bump();
				(NodeKind::ErrorStatement, self.expression())
			}
			Keyword::Call => (NodeKind::CallStatement, self.call()),
			Keyword::Set => (NodeKind::SetStatement, self.assignment()),
			Keyword::Let => (NodeKind::LetStatement, self.assignment()),
			Keyword::LSet => (NodeKind::LSetStatement, self.assignment()),
			Keyword::RSet => (NodeKind::RSetStatement, self.assignment()),
			Keyword::RaiseEvent => (NodeKind::RaiseEventStatement, self.raise_event()),
			Keyword::ReDim => {
				self.bump();
				(NodeKind::RedimStatement, self.redim_variables())
			}
			Keyword::Erase => (NodeKind::EraseStatement, self.erase()),
			Keyword::Print => (NodeKind::PrintStatement, self.print()),
			_ if self.kind() == TokenKind::Question => (NodeKind::PrintStatement, self.print()),
			_ => self.file_statement().unwrap_or_else(|| self.call_or_let()),
		}
	}

	/// Whether the current statement is between `Select Case` and its first `Case`.
	fn is_before_case(&self) -> bool {
		self.block.is_some_and(|id| {
			let block = self.tree.block(id);
			block.kind == BlockKind::SelectCase && !block.has_condition
		})
	}

	/// Whether a word such as `Name` or `Error`, which can also be a variable, starts a
	/// statement. `next` is what follows it.
	fn is_statement_word(&self, next: TokenKind) -> bool {
		!matches!(
			next,
			TokenKind::Equal
				| TokenKind::Dot
				| TokenKind::Bang
				| TokenKind::Newline
				| TokenKind::Colon
				| TokenKind::TypeSuffix
		)
	}

	fn alone(&mut self, kind: NodeKind) -> (NodeKind, Parsed) {
		self.bump();
		(kind, Ok(()))
	}

	/// Reports `If`, `Else` and `ElseIf` after another statement of the line.
	fn check_first(&mut self, word: Token) {
		if !self.is_first {
			self.report(ErrorKind::NotFirst, word.start, word.end);
		}
	}

	fn if_statement(&mut self) -> (NodeKind, Parsed) {
		let word = self.word().token;
		self.bump();
		let condition = self.expression();
		let result = condition.and_then(|()| match self.keyword() {
			// `If a GoTo 10` is accepted without `Then`
			Keyword::GoTo => Ok(()),
			_ => self.expect_word(Keyword::Then, "`Then`"),
		});
		// `Rem` counts as a statement here, but `'` does not
		let is_block = self.kind() == TokenKind::Newline && !self.rem_comment;
		if result.is_err() || is_block {
			if is_block && result.is_ok() {
				self.check_first(word);
			}
			self.open_block(BlockKind::If);
			return (NodeKind::IfStatement, result);
		}
		self.open_block(BlockKind::SingleLineIf);
		self.continues = true;
		(NodeKind::SingleLineIfStatement, result)
	}

	fn else_if(&mut self, block: &mut Option<BlockId>) -> Parsed {
		self.bump();
		// The condition is still read when the block is missing
		if let Ok(id) = self.inside(|kind| kind == BlockKind::If, "ElseIf") {
			*block = Some(id);
			if self.tree.block(id).has_else {
				self.fail_here(ErrorKind::AfterElse);
			}
			self.check_first(self.line[self.at - 1].token);
		}
		self.expression()?;
		self.expect_word(Keyword::Then, "`Then`")?;
		self.continues = true;
		Ok(())
	}

	fn else_clause(&mut self, block: &mut Option<BlockId>) -> Parsed {
		self.bump();
		self.continues = true;
		if self.single_line_ifs > 0 {
			self.single_line_else();
			*block = self.block;
			return Ok(());
		}
		// The rest of the line is still read when the block is missing
		if let Ok(id) = self.inside(|kind| kind == BlockKind::If, "Else") {
			*block = Some(id);
			if self.tree.block(id).has_else {
				self.fail_here(ErrorKind::AfterElse);
			}
			self.check_first(self.line[self.at - 1].token);
			self.tree.blocks[id.index()].has_else |= self.is_active;
		}
		Ok(())
	}

	fn select_case(&mut self) -> Parsed {
		self.bump();
		let result = self.expect_word(Keyword::Case, "`Case`");
		let result = result.and_then(|()| self.expression());
		self.open_block(BlockKind::SelectCase);
		result
	}

	fn case(&mut self, block: &mut Option<BlockId>) -> (NodeKind, Parsed) {
		self.bump();
		let is_else = self.keyword() == Keyword::Else;
		let kind = if is_else {
			NodeKind::CaseElseClause
		} else {
			NodeKind::CaseClause
		};
		if let Ok(id) = self.inside(|kind| kind == BlockKind::SelectCase, "Case") {
			*block = Some(id);
			if self.tree.block(id).has_else {
				self.fail_here(ErrorKind::AfterElse);
			}
			if self.is_active {
				let select = &mut self.tree.blocks[id.index()];
				select.has_condition = true;
				select.has_else |= is_else;
			}
		}
		if is_else {
			self.bump();
			return (kind, Ok(()));
		}
		loop {
			let result = self.case_value();
			if result.is_err() || !self.eat(TokenKind::Comma) {
				return (kind, result);
			}
		}
	}

	fn case_value(&mut self) -> Parsed {
		let mark = self.open();
		let has_is = self.eat_word(Keyword::Is);
		let is_comparison = matches!(
			self.kind(),
			TokenKind::Equal
				| TokenKind::NotEqual
				| TokenKind::Less
				| TokenKind::LessEqual
				| TokenKind::Greater
				| TokenKind::GreaterEqual
		);
		if is_comparison {
			self.bump();
			self.expression()?;
			self.close(NodeKind::CaseComparison, mark);
			return Ok(());
		}
		if has_is {
			return self.expected("a comparison, such as `>`");
		}
		self.expression()?;
		if self.eat_word(Keyword::To) {
			self.expression()?;
			self.close(NodeKind::Range, mark);
		}
		Ok(())
	}

	fn for_statement(&mut self) -> (NodeKind, Parsed) {
		self.bump();
		let is_each = self.eat_word(Keyword::Each);
		let result = if is_each {
			self.for_each_values()
		} else {
			self.for_values()
		};
		let (block, kind) = if is_each {
			(BlockKind::ForEach, NodeKind::ForEachStatement)
		} else {
			(BlockKind::For, NodeKind::ForStatement)
		};
		self.open_block(block);
		(kind, result)
	}

	fn for_each_values(&mut self) -> Parsed {
		self.variable()?;
		self.expect_word(Keyword::In, "`In`")?;
		self.expression()
	}

	fn for_values(&mut self) -> Parsed {
		self.variable()?;
		self.expect(TokenKind::Equal, "`=`")?;
		self.expression()?;
		self.expect_word(Keyword::To, "`To`")?;
		self.expression()?;
		if self.eat_word(Keyword::Step) {
			self.expression()?;
		}
		Ok(())
	}

	/// Something that can get a value: a name with its members and arguments.
	pub(super) fn variable(&mut self) -> Parsed<NodeId> {
		let keyword = self.keyword();
		let is_other = keyword.is_function() || keyword == Keyword::DoEvents;
		if is_other || matches!(self.kind(), TokenKind::LeftParen) {
			return self.expected("a variable");
		}
		self.reference()
	}

	fn do_statement(&mut self) -> Parsed {
		self.bump();
		let has_condition = !self.at_end();
		let result = self.loop_condition();
		let id = self.open_block(BlockKind::Do);
		self.tree.blocks[id.index()].has_condition = has_condition;
		result
	}

	fn loop_clause(&mut self, block: &mut Option<BlockId>) -> Parsed {
		self.bump();
		if let Ok(id) = self.end_block_of(|kind| kind == BlockKind::Do, "Loop") {
			*block = Some(id);
			if !self.at_end() && self.tree.block(id).has_condition {
				return self.fail(ErrorKind::TwoConditions);
			}
		}
		self.loop_condition()
	}

	fn loop_condition(&mut self) -> Parsed {
		let mark = self.open();
		let kind = match self.keyword() {
			Keyword::While => NodeKind::WhileCondition,
			Keyword::Until => NodeKind::UntilCondition,
			_ => return Ok(()),
		};
		self.bump();
		self.expression()?;
		self.close(kind, mark);
		Ok(())
	}

	/// `End`, alone or with the block that it closes.
	fn end(&mut self, block: &mut Option<BlockId>) -> (NodeKind, Parsed) {
		let is_end_if = self.keyword() == Keyword::EndIf;
		self.bump();
		let keyword = match self.keyword() {
			_ if is_end_if => Keyword::If,
			keyword => {
				if self.at_end() {
					if self.procedure().is_none() {
						self.fail_here(ErrorKind::OutsideProcedure);
					}
					return (NodeKind::EndStatement, Ok(()));
				}
				self.bump();
				keyword
			}
		};
		let mut one = |parser: &mut Self, kind, word| {
			let id = parser.end_block_of(|open| open == kind, word)?;
			*block = Some(id);
			Ok(())
		};
		let result = match keyword {
			Keyword::If => one(self, BlockKind::If, "End If"),
			Keyword::With => one(self, BlockKind::With, "End With"),
			Keyword::Select => one(self, BlockKind::SelectCase, "End Select"),
			Keyword::Type => self.end_members(BlockKind::Type, "End Type", block),
			Keyword::Enum => self.end_members(BlockKind::Enum, "End Enum", block),
			Keyword::Sub | Keyword::Function | Keyword::Property => {
				*block = self.procedure();
				match keyword {
					Keyword::Sub => self.end_procedure(&[BlockKind::Sub], "End Sub"),
					Keyword::Function => self.end_procedure(&[BlockKind::Function], "End Function"),
					_ => self.end_procedure(
						&[
							BlockKind::PropertyGet,
							BlockKind::PropertyLet,
							BlockKind::PropertySet,
						],
						"End Property",
					),
				}
			}
			_ => {
				self.fail_here(ErrorKind::Expected("the name of a block, such as `If`"));
				Err(Failed)
			}
		};
		(NodeKind::EndClause, result)
	}

	/// The end of `Type` or `Enum`, after its words.
	pub(super) fn end_members(
		&mut self,
		kind: BlockKind,
		word: &'static str,
		block: &mut Option<BlockId>,
	) -> Parsed {
		let id = self.end_block_of(|open| open == kind, word)?;
		*block = Some(id);
		if self.tree.block(id).start.index() + 1 == self.tree.statements.len() {
			self.fail_here(ErrorKind::NoMembers);
		}
		Ok(())
	}

	fn exit(&mut self) -> Parsed {
		self.bump();
		let keyword = self.keyword();
		let procedure = self.procedure().map(|id| self.tree.block(id).kind);
		let is_inside = match keyword {
			Keyword::Do => self.is_in_loop(&[BlockKind::Do]),
			Keyword::For => self.is_in_loop(&[BlockKind::For, BlockKind::ForEach]),
			Keyword::Sub => procedure == Some(BlockKind::Sub),
			Keyword::Function => procedure == Some(BlockKind::Function),
			Keyword::Property => matches!(
				procedure,
				Some(BlockKind::PropertyGet | BlockKind::PropertyLet | BlockKind::PropertySet)
			),
			_ => return self.expected("`Do`, `For`, `Function`, `Property` or `Sub`"),
		};
		self.bump();
		if !is_inside {
			self.fail_here(ErrorKind::ExitOutside);
		}
		Ok(())
	}

	/// Whether one of these loops is around the statement. If there are too many blocks to look
	/// at all of them, it answers that there is one.
	fn is_in_loop(&self, kinds: &[BlockKind]) -> bool {
		let mut next = self.block;
		for _ in 0..200 {
			let Some(id) = next else { return false };
			let block = self.tree.block(id);
			if kinds.contains(&block.kind) {
				return true;
			}
			next = block.parent;
		}
		true
	}

	/// `GoTo` and `GoSub`
	fn jump(&mut self) -> Parsed {
		self.bump();
		self.label_reference(true)
	}

	/// The label or the line number that a statement refers to.
	fn label_reference(&mut self, only: bool) -> Parsed {
		if self.kind() == TokenKind::Integer {
			self.leaf(NodeKind::LabelReference);
			return Ok(());
		}
		let is_name = match self.kind() {
			TokenKind::Name => !self.keyword().is_reserved(),
			TokenKind::BracketedName => true,
			_ => false,
		};
		if !is_name {
			return self.expected(if only { "a label" } else { "`Next` or a label" });
		}
		self.leaf(NodeKind::LabelReference);
		Ok(())
	}

	fn on(&mut self) -> (NodeKind, Parsed) {
		self.bump();
		if self.eat_word(Keyword::Local) || self.keyword() == Keyword::Error {
			let follows = self.peek(1).token.kind;
			if !matches!(follows, TokenKind::Dot | TokenKind::LeftParen) {
				return (NodeKind::OnErrorStatement, self.on_error());
			}
		}
		let kind = NodeKind::OnGotoStatement;
		if let Err(failed) = self.expression() {
			return (kind, Err(failed));
		}
		let kind = match self.keyword() {
			Keyword::GoTo => kind,
			Keyword::GoSub => NodeKind::OnGosubStatement,
			_ => return (kind, self.expected("`GoTo` or `GoSub`")),
		};
		self.bump();
		loop {
			let result = self.label_reference(true);
			if result.is_err() || !self.eat(TokenKind::Comma) {
				return (kind, result);
			}
		}
	}

	fn on_error(&mut self) -> Parsed {
		self.expect_word(Keyword::Error, "`Error`")?;
		if self.eat_word(Keyword::Resume) {
			return self.expect_word(Keyword::Next, "`Next`");
		}
		self.eat_word(Keyword::Go);
		if !self.eat_word(Keyword::GoTo) {
			self.expect_word(Keyword::To, "`GoTo` or `Resume Next`")?;
		}
		if self.kind() == TokenKind::Minus {
			let mark = self.open();
			self.bump();
			if self.token_text() != "1" {
				return self.expected("`1`");
			}
			self.bump();
			self.close(NodeKind::LabelReference, mark);
			return Ok(());
		}
		self.label_reference(true)
	}

	fn resume(&mut self) -> Parsed {
		self.bump();
		if self.at_end() || self.eat_word(Keyword::Next) {
			return Ok(());
		}
		self.label_reference(false)
	}

	fn call(&mut self) -> Parsed {
		self.bump();
		let is_other = matches!(
			self.keyword(),
			Keyword::Me | Keyword::Date | Keyword::TypeOf | Keyword::New
		);
		let is_name = matches!(
			self.kind(),
			TokenKind::Name | TokenKind::BracketedName | TokenKind::Dot | TokenKind::Bang
		);
		let is_me = self.keyword() == Keyword::Me && self.peek(1).token.kind != TokenKind::Dot;
		if !is_name || (is_other && self.keyword() != Keyword::Me) || is_me {
			return self.expected("the name of a procedure");
		}
		self.reference().map(|_| ())
	}

	/// `Set`, `Let`, `LSet` and `RSet`
	fn assignment(&mut self) -> Parsed {
		self.bump();
		self.variable()?;
		self.expect(TokenKind::Equal, "`=`")?;
		self.expression()
	}

	fn raise_event(&mut self) -> Parsed {
		self.bump();
		let mark = self.open();
		self.name_as(NodeKind::NameExpression)?;
		while self.member(mark)?.is_some() {}
		if self.kind() == TokenKind::LeftParen {
			self.arguments_in_parentheses(Arguments::Event)?;
		}
		Ok(())
	}

	/// The variable of `ReDim`, which must end with its bounds.
	pub(super) fn redim_target(&mut self) -> Parsed {
		let mark = self.open();
		match self.kind() {
			TokenKind::Dot | TokenKind::Bang => {
				self.with_member(mark)?;
			}
			_ if self.keyword() == Keyword::Me => self.leaf(NodeKind::MeExpression),
			_ => {
				self.name_as(NodeKind::NameExpression)?;
			}
		}
		let mut has_bounds = false;
		loop {
			let is_member = self.kind() == TokenKind::Bang;
			if is_member || (has_bounds && self.kind() == TokenKind::LeftParen) {
				return self.fail(ErrorKind::Unexpected);
			}
			if self.kind() == TokenKind::LeftParen {
				self.arguments_in_parentheses(Arguments::Bounds)?;
				let list = self.pending.last().copied();
				has_bounds = list.is_some_and(|id| self.tree.children(id).next().is_some());
				self.close(NodeKind::IndexExpression, mark);
			} else if self.member(mark)?.is_some() {
				has_bounds = false;
			} else if has_bounds {
				return Ok(());
			} else {
				return self.expected("the bounds of the array, such as `(1 To 3)`");
			}
		}
	}

	fn erase(&mut self) -> Parsed {
		self.bump();
		loop {
			self.variable()?;
			if !self.eat(TokenKind::Comma) {
				return Ok(());
			}
		}
	}

	/// `#1` or `1`, for a statement on files.
	pub(super) fn file_number(&mut self, needs_hash: bool) -> Parsed {
		let mark = self.open();
		// In `Print#1`, the tokenizer reads the symbol as a type
		let is_suffix = self.kind() == TokenKind::TypeSuffix && self.token_text() == "#";
		if is_suffix {
			self.bump();
		} else if !self.eat(TokenKind::Hash) && needs_hash {
			return self.expected("`#` and the number of a file");
		}
		self.expression()?;
		self.close(NodeKind::FileNumber, mark);
		Ok(())
	}

	/// Whether `#` follows the word at the current position.
	fn has_file_number(&self) -> bool {
		let next = self.peek(1).token;
		next.kind == TokenKind::Hash
			|| (next.kind == TokenKind::TypeSuffix && next.text(self.code) == "#")
	}

	fn print(&mut self) -> Parsed {
		let has_number = self.has_file_number();
		self.bump();
		if has_number {
			self.file_number(true)?;
			self.expect(TokenKind::Comma, "`,`")?;
		}
		self.output_list()
	}

	/// What `Print` and `Write` write. The separators are optional: the editor adds `;`.
	fn output_list(&mut self) -> Parsed {
		let mark = self.open();
		while !self.at_end() {
			match self.kind() {
				TokenKind::Comma | TokenKind::Semicolon => {
					self.bump();
					continue;
				}
				_ => {}
			}
			let position = self.open();
			match self.keyword() {
				Keyword::Spc => {
					self.bump();
					self.expect(TokenKind::LeftParen, "`(`")?;
					self.expression()?;
					self.expect(TokenKind::RightParen, "`)`")?;
					self.close(NodeKind::OutputPosition, position);
				}
				Keyword::Tab => {
					self.bump();
					if self.eat(TokenKind::LeftParen) {
						self.expression()?;
						self.expect(TokenKind::RightParen, "`)`")?;
					}
					self.close(NodeKind::OutputPosition, position);
				}
				_ => self.expression()?,
			}
		}
		self.close(NodeKind::OutputList, mark);
		Ok(())
	}

	/// The statements on files, and the ones that start with a word that can be a name.
	fn file_statement(&mut self) -> Option<(NodeKind, Parsed)> {
		let next = self.peek(1);
		Some(match self.keyword() {
			Keyword::Open => (NodeKind::OpenStatement, self.open_file()),
			Keyword::Close => (NodeKind::CloseStatement, self.close_files()),
			Keyword::Write => (NodeKind::WriteStatement, self.write()),
			Keyword::Input => (NodeKind::InputStatement, self.input()),
			Keyword::Get => (NodeKind::GetStatement, self.record(false)),
			Keyword::Put => (NodeKind::PutStatement, self.record(true)),
			Keyword::Seek => {
				self.bump();
				(NodeKind::SeekStatement, self.number_and_value(false))
			}
			Keyword::Lock => (NodeKind::LockStatement, self.lock()),
			Keyword::Unlock => (NodeKind::UnlockStatement, self.lock()),
			Keyword::Mid | Keyword::MidB
				if next.token.kind != TokenKind::TypeSuffix
					&& next.token.kind != TokenKind::LeftParen
					&& self.is_statement_word(next.token.kind) =>
			{
				self.bump();
				(NodeKind::MidStatement, self.expected("`(`"))
			}
			// Not `Width 1, 5`, which the editor refuses
			Keyword::Width if self.is_statement_word(next.token.kind) => {
				self.bump();
				(NodeKind::WidthStatement, self.number_and_value(true))
			}
			Keyword::Line
				if next.token.kind == TokenKind::Name && next.keyword != Keyword::Step =>
			{
				self.bump();
				if self.keyword() != Keyword::Input {
					return Some((NodeKind::LineInputStatement, self.expected("`Input`")));
				}
				(NodeKind::LineInputStatement, self.line_input())
			}
			Keyword::Name if self.is_statement_word(next.token.kind) => {
				(NodeKind::NameStatement, self.rename())
			}
			_ => return None,
		})
	}

	fn open_file(&mut self) -> Parsed {
		self.bump();
		self.expression()?;
		if self.keyword() == Keyword::For {
			let mark = self.open();
			self.bump();
			let is_mode = matches!(
				self.keyword(),
				Keyword::Append
					| Keyword::Binary
					| Keyword::Input
					| Keyword::Output
					| Keyword::Random
			);
			if !is_mode {
				return self.expected("`Append`, `Binary`, `Input`, `Output` or `Random`");
			}
			self.bump();
			self.close(NodeKind::FileMode, mark);
		}
		if self.keyword() == Keyword::Access {
			let mark = self.open();
			self.bump();
			self.read_write()?;
			self.close(NodeKind::FileMode, mark);
		}
		if self.keyword() == Keyword::Shared {
			self.leaf(NodeKind::FileMode);
		} else if self.keyword() == Keyword::Lock {
			let mark = self.open();
			self.bump();
			self.read_write()?;
			self.close(NodeKind::FileMode, mark);
		}
		self.expect_word(Keyword::As, "`As`")?;
		self.file_number(false)?;
		if self.keyword() == Keyword::Len {
			let mark = self.open();
			self.bump();
			self.expect(TokenKind::Equal, "`=`")?;
			self.expression()?;
			self.close(NodeKind::RecordLength, mark);
		}
		Ok(())
	}

	fn read_write(&mut self) -> Parsed {
		let can_read = self.eat_word(Keyword::Read);
		let can_write = self.eat_word(Keyword::Write);
		if can_read || can_write {
			Ok(())
		} else {
			self.expected("`Read` or `Write`")
		}
	}

	fn close_files(&mut self) -> Parsed {
		self.bump();
		if self.at_end() {
			return Ok(());
		}
		loop {
			self.file_number(false)?;
			if !self.eat(TokenKind::Comma) {
				return Ok(());
			}
		}
	}

	fn write(&mut self) -> Parsed {
		self.bump();
		self.file_number(true)?;
		self.expect(TokenKind::Comma, "`,`")?;
		self.output_list()
	}

	fn input(&mut self) -> Parsed {
		self.bump();
		self.file_number(true)?;
		self.expect(TokenKind::Comma, "`,`")?;
		loop {
			self.variable()?;
			if !self.eat(TokenKind::Comma) {
				return Ok(());
			}
		}
	}

	fn line_input(&mut self) -> Parsed {
		self.bump();
		self.file_number(true)?;
		self.expect(TokenKind::Comma, "`,`")?;
		self.variable().map(|_| ())
	}

	/// `Get` and `Put`: the record between the commas is optional.
	fn record(&mut self, is_put: bool) -> Parsed {
		self.bump();
		self.file_number(false)?;
		self.expect(TokenKind::Comma, "`,`")?;
		if self.kind() != TokenKind::Comma {
			self.expression()?;
		}
		self.expect(TokenKind::Comma, "`,`")?;
		if self.at_end() {
			return self.expected(if is_put { "a value" } else { "a variable" });
		}
		self.expression()
	}

	/// `Seek #1, 2` and `Width #1, 2`
	fn number_and_value(&mut self, needs_hash: bool) -> Parsed {
		self.file_number(needs_hash)?;
		self.expect(TokenKind::Comma, "`,`")?;
		self.expression()
	}

	/// `Lock` and `Unlock`
	fn lock(&mut self) -> Parsed {
		self.bump();
		self.file_number(false)?;
		if !self.eat(TokenKind::Comma) {
			return Ok(());
		}
		let mark = self.open();
		if self.keyword() != Keyword::To {
			self.expression()?;
		}
		if self.eat_word(Keyword::To) {
			self.expression()?;
			self.close(NodeKind::Range, mark);
		}
		Ok(())
	}

	fn rename(&mut self) -> Parsed {
		self.bump();
		self.expression()?;
		self.expect_word(Keyword::As, "`As`")?;
		self.expression()
	}

	/// A call without `Call`, or an assignment without `Let`.
	fn call_or_let(&mut self) -> (NodeKind, Parsed) {
		let kind = NodeKind::CallStatement;
		let first = self.word();
		let is_mid = matches!(first.keyword, Keyword::Mid | Keyword::MidB);
		let next = self.peek(1).token.kind;
		if first.keyword == Keyword::CDec && !self.is_statement_word(next) {
			self.bump();
			return (kind, self.expected("a value"));
		}
		let has_symbol = first.keyword == Keyword::Error && next == TokenKind::TypeSuffix;
		let last = match self.statement_target() {
			Ok(last) => last,
			Err(failed) => return (kind, Err(failed)),
		};
		if has_symbol && self.kind() == TokenKind::Equal {
			// `Error$ = 1`, which is not a variable as `Error = 1`
			return (kind, self.expected("the end of the statement"));
		}
		if self.kind() == TokenKind::Equal && first.keyword != Keyword::Debug {
			return self.let_value(is_mid, last);
		}
		if first.keyword == Keyword::Debug {
			return (kind, self.debug(last));
		}
		let result = match last {
			Last::Name(Keyword::Print) => self.output_list(),
			Last::Name(Keyword::Line | Keyword::Circle | Keyword::PSet | Keyword::Scale)
				if self.starts_drawing() =>
			{
				self.drawing()
			}
			_ if self.at_end() => match last {
				Last::Index {
					is_value: false,
					name: Keyword::Circle | Keyword::PSet | Keyword::Scale | Keyword::Line,
				} => Ok(()),
				Last::Name(_) | Last::Index { is_value: true, .. } => Ok(()),
				_ => self.expected("`=`"),
			},
			Last::Name(_) => self.arguments(),
			_ => self.expected("`=`"),
		};
		(kind, result)
	}

	fn let_value(&mut self, is_mid: bool, last: Last) -> (NodeKind, Parsed) {
		let is_mid = is_mid && matches!(last, Last::Index { .. });
		let kind = if is_mid {
			NodeKind::MidStatement
		} else {
			NodeKind::LetStatement
		};
		if is_mid {
			let count = self.pending.last().map_or(0, |&target| {
				let list = self.tree.children(target).last();
				list.map_or(0, |list| self.tree.children(list).count())
			});
			if !(2..=3).contains(&count) {
				return (kind, self.expected("`Mid` with 2 or 3 values"));
			}
		}
		self.bump();
		(kind, self.expression())
	}

	/// `Debug.Print` and `Debug.Assert`
	fn debug(&mut self, last: Last) -> Parsed {
		match last {
			Last::Name(Keyword::Print) => self.output_list(),
			Last::Name(Keyword::Assert) if !self.at_end() => {
				let mark: Mark = self.open();
				self.expression()?;
				self.close(NodeKind::ArgumentList, mark);
				Ok(())
			}
			// `Debug.Assert (a)`
			Last::Index {
				is_value: true,
				name: Keyword::Assert,
			} => Ok(()),
			_ => self.expected("`Debug.Print` or `Debug.Assert` with a value"),
		}
	}

	/// Whether the coordinates of `Line (1, 2)-(3, 4)` follow.
	fn starts_drawing(&self) -> bool {
		matches!(self.kind(), TokenKind::LeftParen | TokenKind::Minus)
			|| self.keyword() == Keyword::Step
	}

	/// The drawing methods of forms and reports: `Line`, `Circle`, `PSet` and `Scale`.
	fn drawing(&mut self) -> Parsed {
		let mark = self.open();
		if self.kind() != TokenKind::Minus {
			self.coordinates()?;
		}
		if self.eat(TokenKind::Minus) {
			self.coordinates()?;
		}
		while self.eat(TokenKind::Comma) {
			if !self.at_end() && self.kind() != TokenKind::Comma {
				self.expression()?;
			}
		}
		self.close(NodeKind::ArgumentList, mark);
		Ok(())
	}

	fn coordinates(&mut self) -> Parsed {
		let mark = self.open();
		self.eat_word(Keyword::Step);
		self.expect(TokenKind::LeftParen, "`(`")?;
		self.expression()?;
		self.expect(TokenKind::Comma, "`,`")?;
		self.expression()?;
		self.expect(TokenKind::RightParen, "`)`")?;
		self.close(NodeKind::Coordinates, mark);
		Ok(())
	}

	/// Closes the innermost block without reporting it.
	fn end_unclosed(&mut self) {
		let Some(id) = self.block else { return };
		let block = self.tree.block(id);
		if block.kind == BlockKind::SingleLineIf {
			self.single_line_ifs -= 1;
		}
		self.block = block.parent;
	}
}
