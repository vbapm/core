//! The statements of a declaration file (`.d.vba`), which describes a library.
//!
//! Their parts are read by the same code as in a module. What differs is which statements exist,
//! where they are allowed and that any word can be a name.

use super::declaration::{Parameters, TypeOf};
use super::{Failed, Parsed, Parser};
use crate::error::ErrorKind;
use crate::keyword::Keyword;
use crate::token::TokenKind;
use crate::tree::{BlockId, BlockKind, NodeKind};

const IN_CLASS: &str = "only allowed in `Class`";
const IN_MODULE: &str = "only allowed in `Module`";
const IN_BOTH: &str = "only allowed in `Class` or `Module`";
const OUTSIDE: &str = "not allowed in `Class` or `Module`";

impl Parser<'_> {
	/// Reads a statement. `block` is the block it is in, to change for the lines that close one.
	pub(super) fn library_statement(&mut self, block: &mut Option<BlockId>) -> (NodeKind, Parsed) {
		let is_members = |kind| matches!(kind, Some(BlockKind::Type | BlockKind::Enum));
		if is_members(self.block_kind()) {
			if !self.is_word(1) || !self.starts_declaration() {
				return match self.block_kind() {
					Some(BlockKind::Type) => (NodeKind::TypeMember, self.type_member()),
					_ => (NodeKind::EnumMember, self.enum_member()),
				};
			}
			if self.keyword() != Keyword::End {
				// Its end is missing
				let parent = self.block.and_then(|id| self.tree.block(id).parent);
				self.close_blocks(parent);
				*block = parent;
			}
		}
		let mut count = 0;
		while self.is_word(count + 1) && is_modifier(self.peek(count).keyword) {
			count += 1;
		}
		if count > 1 || (count == 1 && self.keyword() != Keyword::Public) {
			let _: Parsed = self.expected("a public declaration");
		}
		// The name of a variable can be any word, such as `Public Type As Long`
		let word = match self.peek(count).keyword {
			_ if count > 0 && !self.is_word(count + 1) && !self.is_parenthesis(count + 1) => {
				Keyword::None
			}
			keyword => keyword,
		};
		let (kind, place) = match word {
			Keyword::Sub => (NodeKind::SubDeclaration, IN_BOTH),
			Keyword::Function => (NodeKind::FunctionDeclaration, IN_BOTH),
			Keyword::Property => match self.peek(count + 1).keyword {
				Keyword::Get => (NodeKind::PropertyGetDeclaration, IN_BOTH),
				Keyword::Let => (NodeKind::PropertyLetDeclaration, IN_BOTH),
				Keyword::Set => (NodeKind::PropertySetDeclaration, IN_BOTH),
				_ => {
					self.skip(count + 1);
					let result = self.expected("`Get`, `Let` or `Set`");
					return (NodeKind::UnknownStatement, result);
				}
			},
			Keyword::Event => (NodeKind::EventDeclaration, IN_CLASS),
			Keyword::Const => (NodeKind::ConstDeclaration, IN_MODULE),
			Keyword::Enum => (NodeKind::EnumDeclaration, OUTSIDE),
			Keyword::Type => (NodeKind::TypeDeclaration, OUTSIDE),
			Keyword::Alias => (NodeKind::AliasDeclaration, OUTSIDE),
			Keyword::Class => (NodeKind::ClassDeclaration, OUTSIDE),
			Keyword::Module => (NodeKind::ModuleDeclaration, OUTSIDE),
			Keyword::ReadOnly if count > 0 => (NodeKind::ReadOnlyDeclaration, IN_BOTH),
			_ if count > 0 => (NodeKind::VariableDeclaration, IN_BOTH),
			Keyword::Implements => (NodeKind::ImplementsDirective, IN_CLASS),
			Keyword::Attribute => return (NodeKind::Attribute, self.attribute()),
			Keyword::End if self.is_word(1) => return self.library_end(block),
			_ => return (NodeKind::UnknownStatement, self.not_a_declaration()),
		};
		if matches!(
			kind,
			NodeKind::ClassDeclaration | NodeKind::ModuleDeclaration
		) {
			// They are never inside another one, so an end is missing
			self.close_blocks(None);
			*block = None;
		}
		let is_allowed = match place {
			IN_CLASS => self.block_kind() == Some(BlockKind::Class),
			IN_MODULE => self.block_kind() == Some(BlockKind::Module),
			IN_BOTH => self.block.is_some(),
			_ => self.block.is_none(),
		};
		if is_allowed {
			self.reported_outside = false;
		} else {
			let token = self.word().token;
			self.report_once(ErrorKind::WrongPlace(place), token.start, token.end);
		}
		self.skip(count);
		(kind, self.library_declaration(kind))
	}

	/// What follows `Public`.
	fn library_declaration(&mut self, kind: NodeKind) -> Parsed {
		if let Some(block) = match kind {
			NodeKind::EnumDeclaration => Some(BlockKind::Enum),
			NodeKind::TypeDeclaration => Some(BlockKind::Type),
			NodeKind::ClassDeclaration => Some(BlockKind::Class),
			NodeKind::ModuleDeclaration => Some(BlockKind::Module),
			_ => None,
		} {
			self.open_block(block);
			self.bump();
			return self.name_without_suffix();
		}
		let procedure = match kind {
			NodeKind::SubDeclaration => BlockKind::Sub,
			NodeKind::FunctionDeclaration => BlockKind::Function,
			NodeKind::PropertyGetDeclaration => BlockKind::PropertyGet,
			NodeKind::PropertyLetDeclaration => BlockKind::PropertyLet,
			NodeKind::PropertySetDeclaration => BlockKind::PropertySet,
			NodeKind::VariableDeclaration => return self.library_variables(),
			NodeKind::ReadOnlyDeclaration => {
				self.bump();
				return self.library_variables();
			}
			NodeKind::ConstDeclaration => {
				self.bump();
				return self.constants();
			}
			NodeKind::EventDeclaration => {
				self.bump();
				self.name_without_suffix()?;
				if self.kind() == TokenKind::LeftParen {
					self.parameters(Parameters::Procedure)?;
				}
				return Ok(());
			}
			NodeKind::AliasDeclaration => {
				self.bump();
				self.name_without_suffix()?;
				if self.keyword() != Keyword::As {
					return self.expected("`As`");
				}
				return self.as_clause(TypeOf::Parameter);
			}
			_ => {
				self.bump();
				return self.type_name();
			}
		};
		self.procedure_signature(procedure)
	}

	/// The variables after `Public` or `ReadOnly`.
	fn library_variables(&mut self) -> Parsed {
		loop {
			let mark = self.open();
			let has_suffix = self.name()?;
			if self.kind() == TokenKind::LeftParen {
				self.empty_bounds()?;
			}
			if !has_suffix && self.keyword() == Keyword::As {
				self.as_clause(TypeOf::Parameter)?;
			}
			self.close(NodeKind::Variable, mark);
			if !self.eat(TokenKind::Comma) {
				return Ok(());
			}
		}
	}

	/// `End` and the word after it.
	fn library_end(&mut self, block: &mut Option<BlockId>) -> (NodeKind, Parsed) {
		let (kind, word) = match self.peek(1).keyword {
			Keyword::Class => (BlockKind::Class, "End Class"),
			Keyword::Module => (BlockKind::Module, "End Module"),
			Keyword::Enum => (BlockKind::Enum, "End Enum"),
			Keyword::Type => (BlockKind::Type, "End Type"),
			Keyword::Sub | Keyword::Function | Keyword::Property => {
				self.skip(2);
				let token = self.line[self.at - 1].token;
				self.report_once(ErrorKind::ProcedureEnd, token.start, token.end);
				return (NodeKind::EndClause, Err(Failed));
			}
			_ => return (NodeKind::UnknownStatement, self.not_a_declaration()),
		};
		self.skip(2);
		self.reported_outside = false;
		if matches!(kind, BlockKind::Enum | BlockKind::Type) {
			return (NodeKind::EndClause, self.end_members(kind, word, block));
		}
		// Only one of the two can be open
		let is_other = |open| open != kind && matches!(open, BlockKind::Class | BlockKind::Module);
		let result = match self.block_kind().filter(|&open| is_other(open)) {
			Some(open) => {
				self.fail_here(ErrorKind::WrongEnd(open));
				*block = self.block;
				self.end_block();
				Ok(())
			}
			None => self
				.end_block_of(|open| open == kind, word)
				.map(|id| *block = Some(id)),
		};
		(NodeKind::EndClause, result)
	}

	/// Code that only a module can have.
	fn not_a_declaration(&mut self) -> Parsed {
		let token = self.word().token;
		if token.kind == TokenKind::Unknown {
			return self.fail(ErrorKind::UnknownCharacter);
		}
		let is_read_only = self.keyword() == Keyword::ReadOnly && self.is_word(1);
		let name = usize::from(is_read_only);
		if self.block.is_some()
			&& token.kind == TokenKind::Name
			&& self.peek(name + 1).keyword == Keyword::As
		{
			return self.expected("`Public` before the name");
		}
		self.report_once(ErrorKind::NotDeclaration, token.start, token.end);
		Err(Failed)
	}

	/// Lines that follow each other are usually wrong for the same reason, such as the body of a
	/// procedure, so only the first one is reported.
	fn report_once(&mut self, kind: ErrorKind, start: u32, end: u32) {
		if !self.reported_outside {
			self.report(kind, start, end);
			self.reported_outside |= self.is_active;
		}
	}

	/// Whether the line starts with a word that, before a name, is not a member of `Enum` or
	/// `Type`.
	fn starts_declaration(&self) -> bool {
		let keyword = self.keyword();
		is_modifier(keyword)
			|| matches!(
				keyword,
				Keyword::Alias
					| Keyword::Attribute
					| Keyword::Class
					| Keyword::Const
					| Keyword::End
					| Keyword::Enum
					| Keyword::Event
					| Keyword::Function
					| Keyword::Implements
					| Keyword::Module
					| Keyword::Property
					| Keyword::Sub
					| Keyword::Type
			)
	}

	/// Whether there is a name further on the line. `As` is never one without brackets.
	fn is_word(&self, distance: usize) -> bool {
		let word = self.peek(distance);
		matches!(word.token.kind, TokenKind::Name | TokenKind::BracketedName)
			&& word.keyword != Keyword::As
	}

	fn is_parenthesis(&self, distance: usize) -> bool {
		self.peek(distance).token.kind == TokenKind::LeftParen
	}

	fn skip(&mut self, count: usize) {
		for _ in 0..count {
			self.bump();
		}
	}
}

fn is_modifier(keyword: Keyword) -> bool {
	matches!(
		keyword,
		Keyword::Public
			| Keyword::Private
			| Keyword::Friend
			| Keyword::Global
			| Keyword::Static
			| Keyword::Dim
	)
}
