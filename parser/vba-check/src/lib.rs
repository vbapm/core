//! Finds the mistakes in a VBA module that Excel only reports when it compiles the code, such as an
//! undefined label or a missing argument.
//!
//! What a library may declare is not reported, so a mistake can be missed, but correct code must not
//! get one. The rules come from what Excel answered about the modules in `tests/cases`.

mod agreement;
mod declarations;
mod given;
mod libraries;
mod library;
mod name;
mod problem;
mod project;
mod symbols;
mod threads;
mod usage;

use std::cmp::Reverse;
use std::num::NonZeroUsize;

use vba_syntax::{Constants, NodeId, NodeKind, SyntaxTree, TooLong};

pub use library::Library;
pub use problem::{Problem, ProblemKind};

use declarations::Declarations;
use name::Name;
use project::Project;
use symbols::{CallableId, Module, ModuleId, Reader, Type};

/// What a module belongs to.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub enum ModuleKind {
	/// A module of procedures, in a `.bas` file.
	Standard,
	/// A class.
	Class,
	/// The code of a workbook, a sheet or another document.
	Document,
	/// The code of a form.
	Form,
}

impl ModuleKind {
	/// Whether each module describes an object.
	fn is_object(self) -> bool {
		self != ModuleKind::Standard
	}
}

/// A file of a project.
#[derive(Clone, Copy, Debug)]
pub struct File<'a> {
	/// The name of the module.
	pub name: &'a str,
	/// Its code.
	pub code: &'a str,
	/// What it belongs to.
	pub kind: ModuleKind,
}

/// What the code of a project can use besides its own modules.
#[derive(Clone, Copy, Debug, Default)]
pub struct Surroundings<'a> {
	/// The libraries that the project references, in their order. There is nothing for the ones without
	/// a declaration file: a name that is not declared can come from them, so it is not reported.
	pub libraries: &'a [Option<&'a Library<'a>>],
	/// The name of the project, usually `VBAProject`.
	pub project_name: Option<&'a str>,
	/// Whether the files have all the modules of the project, also the documents and the forms.
	pub has_all_modules: bool,
	/// What `#If` can use, or the default of [`Constants`].
	pub constants: Option<&'a Constants>,
}

/// What was found in a file.
#[derive(Debug)]
pub struct Report {
	/// The mistakes in the syntax are in the tree. There is none if the file is too large.
	pub tree: Result<SyntaxTree, TooLong>,
	/// The other mistakes, in the order of their position.
	pub problems: Vec<Problem>,
}

/// Finds the mistakes in all the files of a project. The reports are in the order of the files, and
/// don't depend on the number of threads.
pub fn check_project(
	files: &[File],
	surroundings: &Surroundings,
	threads: NonZeroUsize,
) -> Vec<Report> {
	// The largest ones first, so that no thread ends long after the others
	let mut order: Vec<_> = (0..files.len()).collect();
	order.sort_by_key(|&id| Reverse(files[id].code.len()));
	let default = Constants::default();
	let constants = surroundings.constants.unwrap_or(&default);
	let trees = threads::map(&order, threads, |id| {
		vba_syntax::parse_with(files[id].code, constants)
	});
	// A file that is too large still has a name
	let empty = vba_syntax::parse("").expect("no code is never too large");
	let sources: Vec<_> = files
		.iter()
		.zip(&trees)
		.map(|(file, tree)| Source {
			name: Some(Name(file.name)),
			code: if tree.is_ok() { file.code } else { "" },
			tree: tree.as_ref().unwrap_or(&empty),
			kind: file.kind,
			is_complete: tree.is_ok(),
		})
		.collect();
	let problems = check_sources(&sources, surroundings, &order, threads);
	let reports = trees.into_iter().zip(problems);
	reports
		.map(|(tree, problems)| Report { tree, problems })
		.collect()
}

/// Finds the mistakes in a module, in the order of their position. The tree must come from the same
/// code.
///
/// The mistakes in the syntax are in [`SyntaxTree::errors`] and are not repeated here. A procedure
/// with one of them is not checked, since what it means is not certain.
pub fn check(code: &str, tree: &SyntaxTree, kind: ModuleKind) -> Vec<Problem> {
	let source = Source {
		name: None,
		code,
		tree,
		kind,
		is_complete: true,
	};
	let surroundings = Surroundings::default();
	let problems = check_sources(&[source], &surroundings, &[0], NonZeroUsize::MIN);
	problems.into_iter().flatten().collect()
}

/// A file and its tree.
struct Source<'a> {
	name: Option<Name<'a>>,
	code: &'a str,
	tree: &'a SyntaxTree,
	kind: ModuleKind,
	is_complete: bool,
}

fn check_sources(
	sources: &[Source],
	surroundings: &Surroundings,
	order: &[usize],
	threads: NonZeroUsize,
) -> Vec<Vec<Problem>> {
	let parts = threads::map(order, threads, |id| Part::new(&sources[id], id));
	let mut modules = Vec::with_capacity(parts.len());
	let mut rest = Vec::with_capacity(parts.len());
	for (module, part) in parts {
		modules.push(module);
		rest.push(part);
	}
	let readers: Vec<_> = rest.iter().map(|part| part.reader).collect();
	let project = Project::new(modules, &readers, surroundings);
	threads::map(order, threads, |id| rest[id].check(&project))
}

/// A module that is ready to be checked.
struct Part<'a> {
	reader: Reader<'a>,
	/// The lines before the first procedure.
	head: Vec<Line>,
	/// The lines of each procedure, and what its first line declares.
	procedures: Vec<(Vec<Line>, Option<CallableId>)>,
	/// The mistakes in the declarations.
	problems: Vec<Problem>,
}

impl<'a> Part<'a> {
	fn new(source: &Source<'a>, home: ModuleId) -> (Module<'a>, Self) {
		let (code, tree) = (source.code, source.tree);
		let lines = lines(tree);
		let has_def = |line: &Line| line.kind == NodeKind::DefDirective;
		let is_base = |line: &Line| {
			line.kind == NodeKind::OptionDirective && {
				let mut words = tree.text(line.node, code).split_ascii_whitespace().skip(1);
				words
					.next()
					.is_some_and(|word| word.eq_ignore_ascii_case("Base"))
					&& words.next() == Some("1")
			}
		};
		let reader = Reader {
			code,
			tree,
			default_type: match lines.iter().any(has_def) {
				true => Type::Unknown,
				false => Type::Variant,
			},
			lowest_index: lines.iter().any(is_base).into(),
			is_library: false,
			home,
		};
		let mut problems = Vec::new();
		let first = lines.iter().position(|line| line.procedure().is_some());
		let (head, body) = lines.split_at(first.unwrap_or(lines.len()));
		let mut declarations = Declarations::new(reader, source.name, source.kind, &mut problems);
		declarations.read_head(head);
		let mut procedures: Vec<(Vec<Line>, Option<CallableId>)> = Vec::new();
		for line in body {
			if line.procedure().is_some() {
				procedures.push((Vec::new(), declarations.read_procedure(*line)));
			}
			if let Some((lines, _)) = procedures.last_mut() {
				lines.push(*line);
			}
		}
		let mut module = declarations.finish();
		module.is_complete &= source.is_complete;
		let part = Part {
			reader,
			head: head.to_vec(),
			procedures,
			problems,
		};
		(module, part)
	}

	fn check(&self, project: &Project<'a>) -> Vec<Problem> {
		let mut problems = self.problems.clone();
		agreement::check(self.reader, project, &mut problems);
		usage::check_head(self.reader, project, &self.head, &mut problems);
		for (lines, callable) in &self.procedures {
			usage::check_procedure(self.reader, project, lines, *callable, &mut problems);
		}
		problems.sort_by_key(|problem| (problem.start, problem.end));
		problems
	}
}

/// A statement in the code that is used.
#[derive(Clone, Copy, Debug)]
struct Line {
	node: NodeId,
	kind: NodeKind,
	/// Whether it has a mistake in its syntax.
	is_wrong: bool,
}

impl Line {
	/// The kind of procedure that starts here.
	fn procedure(&self) -> Option<symbols::CallableKind> {
		use symbols::CallableKind::*;
		match self.kind {
			NodeKind::SubDeclaration => Some(Sub),
			NodeKind::FunctionDeclaration => Some(Function),
			NodeKind::PropertyGetDeclaration => Some(PropertyGet),
			NodeKind::PropertyLetDeclaration => Some(PropertyLet),
			NodeKind::PropertySetDeclaration => Some(PropertySet),
			_ => None,
		}
	}
}

/// The statements in the branches of `#If` that are active.
fn lines(tree: &SyntaxTree) -> Vec<Line> {
	let mut errors = tree.errors().iter().peekable();
	let mut lines = Vec::with_capacity(tree.statements().len());
	for statement in tree.statements() {
		let is_active = (statement.branch).is_none_or(|branch| tree.branch(branch).is_active);
		if !is_active {
			continue;
		}
		let node = tree.node(statement.node);
		let mut is_wrong = false;
		// A mistake at the end of a statement is about something missing there
		while errors.next_if(|error| error.start <= node.end).is_some() {
			is_wrong = true;
		}
		lines.push(Line {
			node: statement.node,
			kind: node.kind,
			is_wrong,
		});
	}
	lines
}
