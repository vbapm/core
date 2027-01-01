//! Reads VBA code: splits it into tokens and finds its statements, blocks and expressions.
//!
//! The rules follow Microsoft's specification of the language (MS-VBAL). Where the VBA editor
//! behaves differently, the editor decides. The tests in `tests/editor.rs` and the lines in
//! `tests/lines` record what was checked in Excel.

mod conditional;
mod date;
mod error;
mod keyword;
mod kinds;
mod lexer;
mod parser;
mod token;
mod tree;

pub use conditional::Constants;
pub use error::{ErrorKind, SyntaxError};
pub use lexer::{Lexer, TooLong, tokenize};
pub use parser::{parse, parse_declarations, parse_with};
pub use token::{Token, TokenKind};
pub use tree::{
	Block, BlockId, BlockKind, Branch, BranchId, Node, NodeId, NodeKind, Statement, StatementId,
	SyntaxTree,
};
