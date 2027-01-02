//! Reads the code once, one line at a time.
//!
//! - The tokens of a line, with the lines it continues on, are put in a buffer without the spaces
//!   and the comments. The parser can look ahead in it as far as needed.
//! - A mistake ends its statement: the parser continues after the next `:` or on the next line.
//! - Blocks are not read with recursive functions. The parser only remembers the innermost open
//!   block, and each block knows the one around it. So `#If` can save the state and each branch
//!   can start again from it.

mod block;
mod declaration;
mod directive;
mod expression;
mod library;
mod statement;

use std::collections::HashMap;

use crate::conditional::{Constants, Value};
use crate::error::{ErrorKind, SyntaxError};
use crate::keyword::Keyword;
use crate::lexer::{Lexer, TooLong};
use crate::token::{Token, TokenKind};
use crate::tree::{BlockId, BranchId, Node, NodeId, NodeKind, Statement, StatementId, SyntaxTree};

use directive::Conditional;

/// Reads the code of a module, with the constants of [`Constants::default`].
pub fn parse(code: &str) -> Result<SyntaxTree, TooLong> {
	parse_with(code, &Constants::default())
}

/// Reads the code of a module. It accepts any text: what it does not understand is in
/// [`SyntaxTree::errors`]. The constants decide which branches of `#If` are active.
pub fn parse_with(code: &str, constants: &Constants) -> Result<SyntaxTree, TooLong> {
	read(code, constants, false)
}

/// Reads a declaration file (`.d.vba`), which describes the public parts of a library. Like
/// [`parse_with`], it accepts any text.
///
/// The format is VBA with a few additions, such as `Class`, and without the code of the
/// procedures. Any word can be a name in it, because libraries have members such as `Select`.
pub fn parse_declarations(code: &str, constants: &Constants) -> Result<SyntaxTree, TooLong> {
	read(code, constants, true)
}

fn read(code: &str, constants: &Constants, is_library: bool) -> Result<SyntaxTree, TooLong> {
	let mut parser = Parser {
		code,
		is_library,
		lexer: Lexer::new(code)?,
		line: Vec::new(),
		at: 0,
		last_end: 0,
		rem_comment: false,
		tree: SyntaxTree::default(),
		pending: Vec::new(),
		depth: 0,
		block: None,
		single_line_ifs: 0,
		after_then: false,
		is_first: true,
		continues: false,
		has_procedure: false,
		reported_outside: false,
		constants: constants.values(),
		conditionals: Vec::new(),
		branch: None,
		is_active: true,
	};
	parser.module();
	Ok(parser.tree)
}

/// A mistake was found, and added to the errors.
struct Failed;

type Parsed<T = ()> = Result<T, Failed>;

/// A token of the current line.
#[derive(Clone, Copy)]
struct Word {
	token: Token,
	keyword: Keyword,
	/// Whether there is a space before it on the same line.
	after_space: bool,
}

/// Where a node starts.
#[derive(Clone, Copy)]
struct Mark {
	pending: usize,
	start: u32,
}

/// Everything needed to read the same tokens again in another way.
struct Checkpoint {
	at: usize,
	last_end: u32,
	pending: usize,
	nodes: usize,
	errors: usize,
}

struct Parser<'a> {
	code: &'a str,
	/// Whether the code is a declaration file.
	is_library: bool,
	lexer: Lexer<'a>,
	/// The tokens of the current line. The last one is always a [`TokenKind::Newline`].
	line: Vec<Word>,
	/// The position in `line`.
	at: usize,
	/// The end of the last token that was read.
	last_end: u32,
	/// Whether the line ends with a comment that starts with `Rem`.
	rem_comment: bool,
	tree: SyntaxTree,
	/// The nodes that don't have a parent yet.
	pending: Vec<NodeId>,
	/// The number of expressions around the current one.
	depth: u32,
	/// The innermost open block.
	block: Option<BlockId>,
	/// The number of open `If` on the current line.
	single_line_ifs: u32,
	/// Whether the statement is directly after `Then` or `Else`, where a number is a `GoTo`.
	after_then: bool,
	/// Whether the statement is the first of its line, after the labels.
	is_first: bool,
	/// Whether another statement can follow without `:`, as after `Else`.
	continues: bool,
	/// Whether a procedure was found in the active code.
	has_procedure: bool,
	/// Whether statements outside procedures were reported since the last declaration.
	reported_outside: bool,
	constants: HashMap<String, Value>,
	/// The `#If` around the current line.
	conditionals: Vec<Conditional>,
	branch: Option<BranchId>,
	/// Whether the current branch is active.
	is_active: bool,
}

impl Parser<'_> {
	fn module(&mut self) {
		let mut more = self.next_line();
		while more && self.kind() == TokenKind::Newline {
			more = self.next_line();
		}
		if more && self.keyword() == Keyword::Version && !self.is_library {
			more = self.module_header();
		}
		while more {
			match self.kind() {
				TokenKind::Newline => {}
				TokenKind::Directive => self.directive(),
				_ => self.statements(),
			}
			more = self.next_line();
		}
		self.end_conditionals();
		self.close_blocks(None);
		self.tree.errors.sort_by_key(|error| error.start);
	}

	/// The lines from `VERSION` to `END` in the files of classes and forms. Stops at the line
	/// after them, and returns whether there is one.
	fn module_header(&mut self) -> bool {
		let start = self.word().token.start;
		let mut end;
		let mut depth = 0;
		loop {
			end = self.line_end();
			if !self.next_line() {
				break;
			}
			let before = depth;
			match self.keyword() {
				Keyword::Begin | Keyword::BeginProperty => depth += 1,
				Keyword::End | Keyword::EndProperty => depth -= 1,
				_ => {}
			}
			if depth <= 0 && before == 1 {
				end = self.line_end();
				self.next_line();
				break;
			}
			// Without a block, only lines such as `Object = "{...}"; "file.ocx"` are possible
			let is_object = self.token_text().eq_ignore_ascii_case("object");
			if depth <= 0 && !(is_object || self.at_end()) {
				break;
			}
		}
		let mark = Mark {
			pending: self.pending.len(),
			start,
		};
		self.last_end = end;
		self.close_statement(NodeKind::ModuleHeader, mark, None);
		// The last line was read, but the loop above may have reached the end of the file
		self.line.len() > 1 || self.word().token.end > self.word().token.start
	}

	/// The end of the text of the current line.
	fn line_end(&self) -> u32 {
		match self.line.len() {
			0 | 1 => self.last_end,
			length => self.line[length - 2].token.end,
		}
	}

	/// Reads the next line to the buffer. Returns whether there is one.
	fn next_line(&mut self) -> bool {
		self.line.clear();
		self.at = 0;
		self.rem_comment = false;
		let mut after_space = false;
		let mut continued = false;
		let mut read_any = false;
		for token in self.lexer.by_ref() {
			read_any = true;
			let mut keyword = Keyword::None;
			match token.kind {
				TokenKind::Whitespace => {
					after_space = !continued;
					continue;
				}
				TokenKind::Continuation => {
					after_space = false;
					continued = true;
					continue;
				}
				TokenKind::Comment => {
					self.tree.comments.push(token);
					self.rem_comment = !token.text(self.code).starts_with('\'');
					continue;
				}
				TokenKind::Name => keyword = Keyword::of(token.text(self.code)),
				_ => {}
			}
			self.line.push(Word {
				token,
				keyword,
				after_space,
			});
			after_space = false;
			continued = false;
			if token.kind == TokenKind::Newline {
				return true;
			}
		}
		let end = self.code.len() as u32;
		self.line.push(Word {
			token: Token {
				kind: TokenKind::Newline,
				start: end,
				end,
			},
			keyword: Keyword::None,
			after_space: false,
		});
		read_any
	}

	fn word(&self) -> Word {
		self.line[self.at]
	}

	/// A word further on the line, or the end of the line.
	fn peek(&self, distance: usize) -> Word {
		self.line[(self.at + distance).min(self.line.len() - 1)]
	}

	fn kind(&self) -> TokenKind {
		self.word().token.kind
	}

	fn keyword(&self) -> Keyword {
		self.word().keyword
	}

	fn token_text(&self) -> &str {
		self.word().token.text(self.code)
	}

	/// Moves to the next token, but never past the end of the line.
	fn bump(&mut self) {
		self.last_end = self.word().token.end;
		if self.at + 1 < self.line.len() {
			self.at += 1;
		}
	}

	fn eat(&mut self, kind: TokenKind) -> bool {
		let found = self.kind() == kind;
		if found {
			self.bump();
		}
		found
	}

	fn eat_word(&mut self, keyword: Keyword) -> bool {
		let found = self.keyword() == keyword;
		if found {
			self.bump();
		}
		found
	}

	fn expect(&mut self, kind: TokenKind, what: &'static str) -> Parsed {
		if self.eat(kind) {
			Ok(())
		} else {
			self.expected(what)
		}
	}

	fn expect_word(&mut self, keyword: Keyword, what: &'static str) -> Parsed {
		if self.eat_word(keyword) {
			Ok(())
		} else {
			self.expected(what)
		}
	}

	/// Whether the statement can end here. `Else` always ends one, and cannot be in another place.
	fn at_end(&self) -> bool {
		matches!(self.kind(), TokenKind::Newline | TokenKind::Colon)
			|| self.keyword() == Keyword::Else
	}

	/// Adds an error, unless the code is in a branch that is not active.
	fn report(&mut self, kind: ErrorKind, start: u32, end: u32) {
		if self.is_active {
			self.tree.errors.push(SyntaxError { kind, start, end });
		}
	}

	/// Reports the token that was found where something else is needed.
	fn expected<T>(&mut self, what: &'static str) -> Parsed<T> {
		self.fail(ErrorKind::Expected(what))
	}

	/// Reports a mistake at the current token.
	fn fail<T>(&mut self, kind: ErrorKind) -> Parsed<T> {
		let token = self.word().token;
		match token.kind {
			TokenKind::Newline => self.report(kind, self.last_end, self.last_end),
			TokenKind::Unknown => {
				self.report(ErrorKind::UnknownCharacter, token.start, token.end);
			}
			_ => self.report(kind, token.start, token.end),
		}
		Err(Failed)
	}

	/// Reports text after the end of a statement.
	fn unexpected<T>(&mut self) -> Parsed<T> {
		let previous = self.line[self.at.saturating_sub(1)].token;
		if previous.kind == TokenKind::TypeSuffix && previous.text(self.code) == "&" {
			self.report(
				ErrorKind::SpaceBeforeAmpersand,
				previous.start,
				previous.end,
			);
			return Err(Failed);
		}
		self.fail(ErrorKind::Unexpected)
	}

	fn open(&self) -> Mark {
		Mark {
			pending: self.pending.len(),
			start: self.word().token.start,
		}
	}

	/// Creates a node. Its children are the nodes created since the mark.
	fn close(&mut self, kind: NodeKind, mark: Mark) -> NodeId {
		let nodes = &mut self.tree.nodes;
		let children = &self.pending[mark.pending..];
		for pair in children.windows(2) {
			nodes[pair[0].index()].next = Some(pair[1]);
		}
		let first_child = children.first().copied();
		self.pending.truncate(mark.pending);
		let id = NodeId::new(nodes.len());
		nodes.push(Node {
			kind,
			// A node without text, such as an empty list, is after the last token
			start: mark.start.min(self.last_end),
			end: self.last_end,
			first_child,
			next: None,
		});
		self.pending.push(id);
		id
	}

	/// Creates a node without text before the current token.
	fn empty(&mut self, kind: NodeKind) {
		let mark = self.open();
		let id = self.close(kind, mark);
		let node = &mut self.tree.nodes[id.index()];
		(node.start, node.end) = (mark.start, mark.start);
	}

	/// Creates a node from the current token.
	fn leaf(&mut self, kind: NodeKind) {
		let mark = self.open();
		self.bump();
		self.close(kind, mark);
	}

	fn close_statement(&mut self, kind: NodeKind, mark: Mark, block: Option<BlockId>) {
		let node = self.close(kind, mark);
		self.pending.clear();
		self.tree.statements.push(Statement {
			node,
			block,
			branch: self.branch,
		});
	}

	/// The number that the current statement will have.
	fn statement_id(&self) -> StatementId {
		StatementId::new(self.tree.statements.len())
	}

	fn checkpoint(&self) -> Checkpoint {
		Checkpoint {
			at: self.at,
			last_end: self.last_end,
			pending: self.pending.len(),
			nodes: self.tree.nodes.len(),
			errors: self.tree.errors.len(),
		}
	}

	/// Goes back. The nodes that were pending at the checkpoint must still be.
	fn restore(&mut self, checkpoint: Checkpoint) {
		self.at = checkpoint.at;
		self.last_end = checkpoint.last_end;
		self.pending.truncate(checkpoint.pending);
		self.tree.nodes.truncate(checkpoint.nodes);
		self.tree.errors.truncate(checkpoint.errors);
	}
}
