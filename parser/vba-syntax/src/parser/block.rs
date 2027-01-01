//! Opening and closing blocks.

use super::{Failed, Parsed, Parser};
use crate::error::ErrorKind;
use crate::tree::{Block, BlockId, BlockKind, NodeKind};

/// How many open blocks are searched for the one that a line such as `Next` closes. Without a
/// limit, damaged code could take a time that grows with the square of its length.
const SEARCHED: usize = 200;

impl Parser<'_> {
	pub(super) fn block_kind(&self) -> Option<BlockKind> {
		self.block.map(|id| self.tree.block(id).kind)
	}

	/// The procedure around the current statement.
	pub(super) fn procedure(&self) -> Option<BlockId> {
		self.tree.block(self.block?).procedure
	}

	/// Opens a block that starts with the current statement.
	pub(super) fn open_block(&mut self, kind: BlockKind) -> BlockId {
		let id = BlockId::new(self.tree.blocks.len());
		let procedure = if kind.is_procedure() {
			Some(id)
		} else {
			self.procedure()
		};
		self.tree.blocks.push(Block {
			kind,
			parent: self.block,
			start: self.statement_id(),
			end: None,
			same_as: None,
			procedure,
			has_else: false,
			has_condition: false,
		});
		self.block = Some(id);
		if kind == BlockKind::SingleLineIf {
			self.single_line_ifs += 1;
		}
		id
	}

	/// Finds the innermost open block that `accept` accepts, without leaving the line of an `If`
	/// or the procedure.
	pub(super) fn find_block(&self, accept: impl Fn(BlockKind) -> bool) -> Option<BlockId> {
		let mut next = self.block;
		for _ in 0..SEARCHED {
			let id = next?;
			let block = self.tree.block(id);
			if accept(block.kind) {
				return Some(id);
			}
			if block.kind == BlockKind::SingleLineIf || block.kind.is_procedure() {
				return None;
			}
			next = block.parent;
		}
		None
	}

	/// Closes all the blocks inside `target`, which should not be open any more. Without a target,
	/// closes all the blocks.
	pub(super) fn close_blocks(&mut self, target: Option<BlockId>) {
		while self.block != target {
			let Some(id) = self.block else { return };
			let block = *self.tree.block(id);
			if block.kind == BlockKind::SingleLineIf {
				self.single_line_ifs -= 1;
			} else {
				let header = *self.tree.node(self.tree.statement(block.start).node);
				self.report(ErrorKind::MissingEnd(block.kind), header.start, header.end);
			}
			self.block = block.parent;
		}
	}

	/// Closes the innermost open block, with the current statement.
	pub(super) fn end_block(&mut self) {
		let Some(id) = self.block else { return };
		let end = self.statement_id();
		let is_active = self.is_active;
		let block = &mut self.tree.blocks[id.index()];
		if is_active || block.end.is_none() {
			block.end = Some(end);
		}
		self.block = block.parent;
	}

	/// Closes the innermost open block that `accept` accepts and all the ones in it.
	pub(super) fn end_block_of(
		&mut self,
		accept: impl Fn(BlockKind) -> bool,
		word: &'static str,
	) -> Parsed<BlockId> {
		let id = self.inside(accept, word)?;
		self.end_block();
		Ok(id)
	}

	/// Goes to the innermost open block that `accept` accepts, for a line such as `Else`.
	pub(super) fn inside(
		&mut self,
		accept: impl Fn(BlockKind) -> bool,
		word: &'static str,
	) -> Parsed<BlockId> {
		let Some(id) = self.find_block(accept) else {
			self.fail_here(ErrorKind::NoBlock(word));
			return Err(Failed);
		};
		self.close_blocks(Some(id));
		Ok(id)
	}

	/// Reports the token that was just read.
	pub(super) fn fail_here(&mut self, kind: ErrorKind) {
		let previous = self.line[self.at.saturating_sub(1)].token;
		self.report(kind, previous.start, previous.end);
	}

	/// The `End` of a procedure. `kinds` are the ones it is made for.
	pub(super) fn end_procedure(&mut self, kinds: &[BlockKind], word: &'static str) -> Parsed {
		let procedure = self.procedure().filter(|_| self.single_line_ifs == 0);
		let Some(id) = procedure else {
			self.fail_here(ErrorKind::NoBlock(word));
			return Err(Failed);
		};
		self.close_blocks(Some(id));
		let kind = self.tree.block(id).kind;
		// The editor accepts any of them after `Property Get`
		if !kinds.contains(&kind) && kind != BlockKind::PropertyGet {
			self.fail_here(ErrorKind::WrongEnd(kind));
		}
		self.end_block();
		self.has_procedure |= self.is_active;
		Ok(())
	}

	/// `Next`, with the blocks that it closes: `Next j, i` closes two.
	pub(super) fn next_clause(&mut self) -> Parsed {
		let is_for = |kind| matches!(kind, BlockKind::For | BlockKind::ForEach);
		self.bump();
		// The variables are still read when the block is missing
		let mut id = self.end_block_of(is_for, "Next").ok();
		if self.at_end() {
			return Ok(());
		}
		loop {
			let start = self.word().token.start;
			let variable = self.variable()?;
			let expected = id.and_then(|id| {
				let header = self.tree.statement(self.tree.block(id).start).node;
				self.tree.children(header).next()
			});
			let is_name = |id| self.tree.node(id).kind == NodeKind::NameExpression;
			if let Some(expected) = expected.filter(|&id| is_name(id) && is_name(variable)) {
				let name = self.tree.name(variable, self.code);
				let same = self
					.tree
					.name(expected, self.code)
					.eq_ignore_ascii_case(name);
				if !same && name.is_ascii() {
					self.report(ErrorKind::WrongVariable, start, self.last_end);
				}
			}
			if !self.eat(crate::token::TokenKind::Comma) {
				return Ok(());
			}
			if id.is_some() {
				id = self.end_block_of(is_for, "Next").ok();
			}
		}
	}

	/// At the end of a line, closes the `If` that were opened on it.
	pub(super) fn end_single_line_ifs(&mut self) {
		while self.single_line_ifs > 0 {
			let Some(id) = self.block else { return };
			let parent = self.tree.block(id).parent;
			self.close_blocks(parent);
		}
	}

	/// `Else` on the line of its `If`.
	pub(super) fn single_line_else(&mut self) {
		while let Some(id) = self.block {
			let block = &mut self.tree.blocks[id.index()];
			let parent = block.parent;
			if block.kind == BlockKind::SingleLineIf {
				if !block.has_else {
					block.has_else = true;
					return;
				}
				// The `Else` is for the `If` around this one
				if self.single_line_ifs == 1 {
					self.fail_here(ErrorKind::AfterElse);
					return;
				}
			}
			self.close_blocks(parent);
		}
	}
}
