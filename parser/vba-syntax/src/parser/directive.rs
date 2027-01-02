//! Conditional compilation.
//!
//! All the branches are read, each one from the state at `#If`. After `#End If`, the parser
//! continues with the state at the end of the branch that is active. This gives exactly the blocks
//! that VBA sees.

use super::{Parsed, Parser};
use crate::conditional::{Evaluator, Value, key};
use crate::error::ErrorKind;
use crate::keyword::Keyword;
use crate::token::{Token, TokenKind};
use crate::tree::{BlockId, Branch, BranchId, NodeId, NodeKind, StatementId};

/// An `#If` that is open.
pub(super) struct Conditional {
	/// The blocks that were open at `#If`.
	start: Option<BlockId>,
	/// The blocks that were open at the end of each branch.
	ends: Vec<Option<BlockId>>,
	/// Which of them belongs to the active branch.
	selected: Option<usize>,
	has_else: bool,
	parent: Option<BranchId>,
	parent_is_active: bool,
	/// The position of the `#If` line.
	header: (u32, u32),
}

impl Parser<'_> {
	pub(super) fn directive(&mut self) {
		let mark = self.open();
		self.bump();
		let block = self.block;
		let keyword = self.keyword();
		let mut kind = match keyword {
			Keyword::Const => NodeKind::ConstDirective,
			Keyword::If => NodeKind::IfDirective,
			Keyword::ElseIf => NodeKind::ElseIfDirective,
			Keyword::Else => NodeKind::ElseDirective,
			Keyword::EndIf => NodeKind::EndIfDirective,
			// A branch that is not active can have any other `#End`
			Keyword::End if self.peek(1).keyword == Keyword::If => NodeKind::EndIfDirective,
			_ => NodeKind::UnknownStatement,
		};
		let starts_branch = matches!(kind, NodeKind::ElseIfDirective | NodeKind::ElseDirective);
		let word = self.word().token;
		let outer = self.is_active;
		if starts_branch && outer && !self.end_branch(keyword, word) {
			kind = NodeKind::UnknownStatement;
		}
		// VBA checks the lines that start and end an `#If` even in a branch that is not active
		self.is_active |= matches!(kind, NodeKind::IfDirective | NodeKind::EndIfDirective);
		let mut result = self.directive_text(keyword);
		if result.is_ok() && self.kind() != TokenKind::Newline {
			result = self.unexpected();
		}
		self.at = self.line.len() - 1;
		self.last_end = self.line_end();
		self.is_active = outer;
		// After a branch that is not active, it ignores an `#ElseIf` or `#Else` with a mistake
		if starts_branch && !outer && (result.is_err() || !self.end_branch(keyword, word)) {
			kind = NodeKind::UnknownStatement;
		}
		let condition = self.pending.get(mark.pending).copied();
		let is_true = |parser: &Self| {
			condition.is_some_and(|id| parser.evaluate(id).is_some_and(|value| value.is_true()))
		};
		match kind {
			NodeKind::IfDirective => {
				let is_true = is_true(self);
				self.conditionals.push(Conditional {
					start: self.block,
					ends: Vec::new(),
					selected: None,
					has_else: false,
					parent: self.branch,
					parent_is_active: self.is_active,
					header: (mark.start, self.last_end),
				});
				let branch = self.branch;
				self.close_statement(kind, mark, block);
				self.start_branch(branch, is_true);
				return;
			}
			NodeKind::ElseIfDirective | NodeKind::ElseDirective => {
				let is_true = kind == NodeKind::ElseDirective || is_true(self);
				let parent = self.conditionals.last().and_then(|open| open.parent);
				self.branch = parent;
				let block = self.block;
				self.close_statement(kind, mark, block);
				self.start_branch(parent, is_true);
				return;
			}
			NodeKind::EndIfDirective => self.end_conditional(),
			// VBA also uses the ones in branches that are not active
			NodeKind::ConstDirective => self.define(mark.pending),
			_ => {}
		}
		let block = self.block;
		self.close_statement(kind, mark, block);
	}

	/// The part after `#`.
	fn directive_text(&mut self, keyword: Keyword) -> Parsed {
		match keyword {
			Keyword::Const => {
				self.bump();
				self.name()?;
				self.expect(TokenKind::Equal, "`=`")?;
				self.expression()
			}
			Keyword::If | Keyword::ElseIf => {
				self.bump();
				self.expression()?;
				self.expect_word(Keyword::Then, "`Then`")
			}
			Keyword::Else | Keyword::EndIf => {
				self.bump();
				Ok(())
			}
			Keyword::End => {
				self.bump();
				self.expect_word(Keyword::If, "`If`")
			}
			_ => self.expected("`Const`, `If`, `ElseIf`, `Else` or `End If`"),
		}
	}

	fn parent_is_active(&self) -> bool {
		self.conditionals
			.last()
			.is_none_or(|open| open.parent_is_active)
	}

	/// Starts a branch whose directive is the last statement.
	fn start_branch(&mut self, parent: Option<BranchId>, is_true: bool) {
		let parent_is_active = self.parent_is_active();
		let Some(open) = self.conditionals.last_mut() else {
			return;
		};
		let is_selected = is_true && open.selected.is_none();
		if is_selected {
			open.selected = Some(open.ends.len());
		}
		self.block = open.start;
		self.is_active = parent_is_active && is_selected;
		self.branch = Some(BranchId::new(self.tree.branches.len()));
		self.tree.branches.push(Branch {
			parent,
			start: StatementId::new(self.tree.statements.len() - 1),
			is_active: self.is_active,
		});
	}

	/// Ends a branch at `#ElseIf` or `#Else`. Returns whether there is one.
	fn end_branch(&mut self, keyword: Keyword, word: Token) -> bool {
		let is_else = keyword == Keyword::Else;
		let end = self.block;
		let Some(open) = self.conditionals.last_mut() else {
			let directive = if is_else { "#Else" } else { "#ElseIf" };
			self.report(ErrorKind::NoBlock(directive), word.start, word.end);
			return false;
		};
		open.ends.push(end);
		self.block = open.start;
		let after_else = open.has_else;
		open.has_else |= is_else;
		if after_else {
			let is_active = std::mem::replace(&mut self.is_active, true);
			self.report(ErrorKind::AfterElse, word.start, word.end);
			self.is_active = is_active;
		}
		true
	}

	/// `#End If`
	fn end_conditional(&mut self) {
		let end = self.block;
		let Some(mut open) = self.conditionals.pop() else {
			self.fail_here(ErrorKind::NoBlock("#End If"));
			return;
		};
		open.ends.push(end);
		// Without a branch that is active, nothing is added to the code
		let selected = open.selected.map_or(open.start, |index| open.ends[index]);
		for &other in &open.ends {
			self.join(open.start, selected, other);
		}
		self.block = selected;
		self.branch = open.parent;
		self.is_active = open.parent_is_active;
	}

	/// If two branches left the same blocks open, remembers which ones correspond.
	fn join(&mut self, start: Option<BlockId>, selected: Option<BlockId>, other: Option<BlockId>) {
		let (mut selected, mut other) = (selected, other);
		// The branches of real code rarely open more than one block
		for _ in 0..8 {
			let (Some(first), Some(second)) = (selected, other) else {
				return;
			};
			if first == second || selected == start || other == start {
				return;
			}
			if self.tree.block(first).kind != self.tree.block(second).kind {
				return;
			}
			self.tree.blocks[second.index()].same_as = Some(first);
			selected = self.tree.block(first).parent;
			other = self.tree.block(second).parent;
		}
	}

	/// At the end of the file.
	pub(super) fn end_conditionals(&mut self) {
		while let Some(open) = self.conditionals.last() {
			let (start, end) = open.header;
			self.is_active = open.parent_is_active;
			self.report(ErrorKind::Expected("`#End If` after this line"), start, end);
			let end = self.block;
			if let Some(open) = self.conditionals.last() {
				// The rest of the file belongs to the last branch
				self.block = match open.selected {
					Some(index) => open.ends.get(index).copied().unwrap_or(end),
					None => open.start,
				};
				self.branch = open.parent;
			}
			self.conditionals.pop();
		}
	}
}

impl Parser<'_> {
	fn evaluate(&self, id: NodeId) -> Option<Value> {
		let evaluator = Evaluator {
			tree: &self.tree,
			code: self.code,
			constants: &self.constants,
		};
		evaluator.value(id)
	}

	/// `#Const`, whose nodes are the pending ones.
	fn define(&mut self, first: usize) {
		if let [name, value] = self.pending[first..] {
			let name = key(self.tree.name(name, self.code));
			if let Some(value) = self.evaluate(value) {
				self.constants.insert(name, value);
			}
		}
	}
}
