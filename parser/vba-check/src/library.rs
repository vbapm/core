//! A declaration file, which describes what a library gives to the code of a project.
//!
//! The format is in `docs/design/library-declarations.md`.

use std::collections::HashMap;
use std::ops::Range;

use vba_syntax::{Constants, NodeId, NodeKind, SyntaxError, SyntaxTree, parse_declarations};

use crate::name::Name;
use crate::symbols::{ModuleId, Reader, Type};

/// A library that a project can use, from its declaration file.
pub struct Library<'a> {
	code: &'a str,
	tree: SyntaxTree,
	name: Name<'a>,
	/// Whether it has no other names than the ones in the file.
	is_closed: bool,
	parts: Vec<Part<'a>>,
	by_name: HashMap<Name<'a>, usize>,
}

impl std::fmt::Debug for Library<'_> {
	fn fmt(&self, formatter: &mut std::fmt::Formatter) -> std::fmt::Result {
		formatter.write_str(self.name.0)
	}
}

#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub(crate) enum PartKind {
	Enum,
	Module,
	Class,
	Alias,
	/// `Type`. Nothing is checked about it yet.
	Record,
}

/// An `Enum`, a class or another part of a library.
pub(crate) struct Part<'a> {
	pub(crate) kind: PartKind,
	pub(crate) name: Name<'a>,
	/// The position of its statements, without the first line.
	lines: Range<usize>,
	pub(crate) is_closed: bool,
	pub(crate) is_creatable: bool,
	/// Whether its members can be used without an object.
	pub(crate) is_global: bool,
	/// Whether its name is also an object.
	pub(crate) has_instance: bool,
}

/// An attribute: the member that it is about if there is one, its name and its value.
type Attribute<'a> = (Option<Name<'a>>, Name<'a>, &'a str);

impl<'a> Library<'a> {
	/// Reads a declaration file. With a mistake, nothing in it would be certain, so the mistakes are
	/// returned instead.
	pub fn new(code: &'a str) -> Result<Self, Vec<SyntaxError>> {
		// It only fails for more than 4 GB
		let tree = parse_declarations(code, &Constants::default()).unwrap_or_default();
		if !tree.errors().is_empty() {
			return Err(tree.errors().to_vec());
		}
		let mut library = Library {
			code,
			tree,
			name: Name(""),
			is_closed: false,
			parts: Vec::new(),
			by_name: HashMap::new(),
		};
		for index in 0..library.tree.statements().len() {
			library.add(index);
		}
		Ok(library)
	}

	/// The name of the library, such as `Excel`.
	pub fn name(&self) -> &'a str {
		self.name.0
	}

	/// Adds a statement to the part that it belongs to, or a new part.
	fn add(&mut self, index: usize) {
		if !self.is_active(index) {
			return;
		}
		let statement = self.tree.statements()[index];
		let kind = match self.tree.node(statement.node).kind {
			NodeKind::EnumDeclaration => PartKind::Enum,
			NodeKind::ModuleDeclaration => PartKind::Module,
			NodeKind::ClassDeclaration => PartKind::Class,
			NodeKind::AliasDeclaration => PartKind::Alias,
			NodeKind::TypeDeclaration => PartKind::Record,
			kind => {
				let part = match statement.block {
					Some(_) => self.parts.last_mut(),
					None => None,
				};
				if let Some(part) = part {
					part.lines.end = index + 1;
				}
				if kind == NodeKind::Attribute {
					self.add_attribute(statement.node, statement.block.is_some());
				}
				return;
			}
		};
		let Some(name) = self.tree.child(statement.node, NodeKind::Name) else {
			return;
		};
		let name = Name(self.tree.name(name, self.code));
		// The line of an `Alias` is all there is
		let start = index + usize::from(kind != PartKind::Alias);
		self.by_name.insert(name, self.parts.len());
		self.parts.push(Part {
			kind,
			name,
			lines: start..index + 1,
			is_closed: false,
			is_creatable: false,
			is_global: false,
			has_instance: false,
		});
	}

	/// Reads an attribute of the library or of its last part.
	fn add_attribute(&mut self, node: NodeId, is_in_part: bool) {
		let Some((None, name, value)) = self.attribute(node) else {
			return;
		};
		let is_true = value.eq_ignore_ascii_case("True");
		let part = self.parts.last_mut().filter(|_| is_in_part);
		let is = |known| name == Name(known);
		match part {
			None if is("VB_Name") => self.name = Name(value.trim_matches('"')),
			None if is("Lib_Closed") => self.is_closed = is_true,
			Some(part) if is("Lib_Closed") => part.is_closed = is_true,
			Some(part) if is("VB_Creatable") => part.is_creatable = is_true,
			Some(part) if is("VB_GlobalNameSpace") => part.is_global = is_true,
			Some(part) if is("VB_PredeclaredId") => part.has_instance = is_true,
			_ => {}
		}
	}

	/// Whether `#If` keeps a statement.
	fn is_active(&self, index: usize) -> bool {
		let branch = self.tree.statements()[index].branch;
		branch.is_none_or(|id| self.tree.branch(id).is_active)
	}

	pub(crate) fn is_named(&self, name: Name) -> bool {
		self.name == name
	}

	/// Whether a name that is not in the library does not exist.
	pub(crate) fn is_closed(&self) -> bool {
		self.is_closed
	}

	pub(crate) fn parts(&self) -> &[Part<'a>] {
		&self.parts
	}

	pub(crate) fn index(&self, name: Name) -> Option<usize> {
		// The names of the parts can live longer than the other one
		let by_name: &HashMap<Name, usize> = &self.by_name;
		by_name.get(&name).copied()
	}

	pub(crate) fn reader(&'a self, home: ModuleId) -> Reader<'a> {
		Reader {
			code: self.code,
			tree: &self.tree,
			default_type: Type::Unknown,
			lowest_index: 0,
			home,
			is_library: true,
		}
	}

	/// The statements of a part, in the branches of `#If` that are active.
	pub(crate) fn lines(&self, part: &Part) -> impl Iterator<Item = NodeId> {
		let lines = part.lines.clone().filter(|&index| self.is_active(index));
		lines.map(|index| self.tree.statements()[index].node)
	}

	/// The statements of a part that are of some kind.
	pub(crate) fn lines_of(&self, part: &Part, kind: NodeKind) -> impl Iterator<Item = NodeId> {
		self.lines(part)
			.filter(move |&node| self.tree.node(node).kind == kind)
	}

	pub(crate) fn attribute(&self, node: NodeId) -> Option<Attribute<'a>> {
		let (tree, code) = (&self.tree, self.code);
		let mut parts = tree.children(node);
		let first = Name(tree.name(parts.next()?, code));
		let second = parts.next()?;
		match tree.node(second).kind {
			NodeKind::Name => {
				let value = tree.text(parts.next()?, code);
				Some((Some(first), Name(tree.name(second, code)), value))
			}
			_ => Some((None, first, tree.text(second, code))),
		}
	}
}
