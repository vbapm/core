//! Checks how the names of the module are used.

use std::collections::HashSet;
use std::collections::hash_map::{Entry as MapEntry, HashMap};

use vba_syntax::{NodeId, NodeKind};

use crate::declarations::MOST_PARAMETERS;
use crate::given::{Given, Wanted};
use crate::name::Name;
use crate::problem::{Problem, ProblemKind};
use crate::project::{Class, Global, Project, Target};
use crate::symbols::{
	Array, Callable, CallableId, CallableKind, Definition, Entry, Module, ModuleId, Parameter,
	Property, Reader, Shape, Symbol, Type,
};
use crate::{Line, ModuleKind, library};

/// The functions that can be in a constant value.
const CONSTANT_FUNCTIONS: &[&str] = &[
	"Abs", "CBool", "CByte", "CCur", "CDate", "CDbl", "CInt", "CLng", "CSng", "CStr", "CVar",
	"Fix", "Int", "Len", "LenB", "Sgn",
];

/// What a statement does with a name, its members and its arguments.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
enum Role {
	/// Reads the value.
	Value,
	/// Reads an object, as after `Set a =`.
	Object,
	/// Calls it as a statement, with these arguments if they are not in parentheses.
	Call(Option<NodeId>),
	/// `a = 1`
	Let,
	/// `Set a = b`
	Set,
	/// Gives it a value in another way, such as `Input #1, a`.
	Assign,
	/// The variable of `For`.
	For,
	/// The variable of `For Each`, and whether it reads an array.
	ForEach {
		in_array: bool,
	},
	/// What `For Each` reads.
	Source,
	/// The object of `With`.
	With,
	/// The array of `LBound` or `UBound`.
	Bound,
	Erase,
	/// `ReDim`, with the type if there is one.
	ReDim(Option<NodeId>),
}

impl Role {
	fn is_assignment(self) -> bool {
		use Role::*;
		matches!(
			self,
			Let | Set | Assign | For | ForEach { .. } | Erase | ReDim(_)
		)
	}
}

/// What is known about a part of an expression.
#[derive(Clone, Copy, Debug)]
enum State<'a> {
	Unknown,
	Value(Shape<'a>),
	Constant,
	Me,
	/// The name of a module of procedures. Only its members have a value.
	Procedures(ModuleId),
}

/// What a name means.
#[derive(Clone, Copy, Debug)]
enum Found<'a> {
	Entry(Entry<'a>),
	Module(ModuleId),
	/// The object that a document, a form or some classes have with their own name.
	Instance(ModuleId),
	/// It does not exist.
	Undeclared,
	/// Not known, or already reported.
	Nothing,
}

struct Checker<'a, 'm, 'p> {
	reader: Reader<'a>,
	kind: ModuleKind,
	project: &'m Project<'a>,
	module: &'m Module<'a>,
	locals: HashMap<Name<'a>, Entry<'a>>,
	/// The name of the function or `Property Get`, which is also the variable of its result.
	own_name: Option<Name<'a>>,
	/// The names that were reported because they are used before their declaration.
	too_early: HashSet<Name<'a>>,
	/// The names that were reported because nothing declares them.
	undeclared: HashSet<Name<'a>>,
	/// The object of each `With` around the current statement.
	with: Vec<State<'a>>,
	/// The variable that the last reference is, and not only the value of one.
	variable: Option<Shape<'a>>,
	/// The array of `a()`, until the reference is complete.
	whole_array: Option<Shape<'a>>,
	/// The argument of a statement such as `a (b)`, which is a value.
	value_list: Option<NodeId>,
	/// The arguments that remain to be checked, and their parameters.
	wanted: Vec<(NodeId, Wanted<'a>)>,
	/// The parts that remain to be checked.
	pending: Vec<(NodeId, Role)>,
	problems: &'p mut Vec<Problem>,
}

/// Checks the lines before the first procedure.
pub(crate) fn check_head<'a>(
	reader: Reader<'a>,
	project: &Project<'a>,
	lines: &[Line],
	problems: &mut Vec<Problem>,
) {
	let mut checker = Checker::new(reader, project, problems);
	// The position of the `Type` that contains the line
	let mut open_type = 0;
	for line in lines.iter().filter(|line| !line.is_wrong) {
		match line.kind {
			NodeKind::TypeDeclaration => open_type = checker.start(line.node),
			NodeKind::VariableDeclaration | NodeKind::ConstDeclaration => {
				checker.declaration(line.node);
				checker.public_records(line.node);
			}
			NodeKind::EventDeclaration | NodeKind::DeclareStatement => checker.types(line.node),
			NodeKind::EnumMember => checker.constant_parts(line.node),
			NodeKind::TypeMember => checker.type_member(line.node, open_type),
			_ => {}
		}
	}
}

/// Checks a procedure. The callable is missing if there is a mistake in its first line.
pub(crate) fn check_procedure<'a>(
	reader: Reader<'a>,
	project: &Project<'a>,
	lines: &[Line],
	callable: Option<CallableId>,
	problems: &mut Vec<Problem>,
) {
	let Some(callable) = callable.map(|id| project.callable(id)) else {
		return;
	};
	if lines.iter().any(|line| line.is_wrong) {
		return;
	}
	let mut checker = Checker::new(reader, project, problems);
	checker.header(lines[0], callable);
	checker.read_locals(&lines[1..]);
	checker.labels(&lines[1..]);
	for line in &lines[1..] {
		checker.statement(line);
	}
}

impl<'a, 'm, 'p> Checker<'a, 'm, 'p> {
	fn new(reader: Reader<'a>, project: &'m Project<'a>, problems: &'p mut Vec<Problem>) -> Self {
		let module = project.at(reader.home);
		Checker {
			reader,
			kind: module.kind,
			project,
			module,
			locals: HashMap::new(),
			own_name: None,
			too_early: HashSet::new(),
			undeclared: HashSet::new(),
			with: Vec::new(),
			variable: None,
			whole_array: None,
			value_list: None,
			wanted: Vec::new(),
			pending: Vec::new(),
			problems,
		}
	}

	fn report(&mut self, kind: ProblemKind, node: NodeId) {
		self.problems
			.push(Problem::at(kind, self.reader.tree, node));
	}

	fn node_kind(&self, id: NodeId) -> NodeKind {
		self.reader.tree.node(id).kind
	}

	fn start(&self, id: NodeId) -> u32 {
		self.reader.tree.node(id).start
	}

	fn children(&self, id: NodeId) -> impl Iterator<Item = NodeId> + Clone + use<'a> {
		let tree = self.reader.tree;
		tree.children(id)
	}

	fn text(&self, id: NodeId) -> &'a str {
		self.reader.tree.text(id, self.reader.code)
	}

	/// Whether something of this type can never be an object.
	fn is_plain(&self, shape: Shape<'a>) -> bool {
		matches!(
			self.project.class(shape),
			Class::Simple | Class::Record | Class::Enum
		)
	}

	// Declarations

	fn header(&mut self, line: Line, callable: &Callable<'a>) {
		if matches!(
			callable.kind,
			CallableKind::Function | CallableKind::PropertyGet
		) {
			let name = self.reader.name(callable.name_node);
			self.own_name = Some(name);
			self.add_local(callable.name_node, Symbol::Variable(callable.result), 0);
		}
		// The default values cannot use the parameters
		if let Some(list) = self.reader.child(line.node, NodeKind::ParameterList) {
			for parameter in self.children(list) {
				self.constant_parts(parameter);
			}
		}
		self.types(line.node);
		for parameter in &callable.parameters {
			self.add_local(parameter.name_node, Symbol::Variable(parameter.shape), 0);
			let is_record = self.project.class(parameter.shape) == Class::Record;
			if is_record && (parameter.by_value == Some(true) || parameter.is_optional) {
				self.report(ProblemKind::RecordParameter, parameter.name_node);
			}
		}
	}

	fn add_local(&mut self, name_node: NodeId, symbol: Symbol<'a>, start: u32) {
		let entry = Entry {
			symbol,
			start,
			is_public: false,
		};
		match self.locals.entry(self.reader.name(name_node)) {
			MapEntry::Vacant(place) => {
				place.insert(entry);
			}
			MapEntry::Occupied(mut place) => {
				place.get_mut().symbol = Symbol::Ambiguous;
				self.report(ProblemKind::DuplicateName, name_node);
			}
		}
	}

	/// Adds the variables and constants of the procedure.
	fn read_locals(&mut self, lines: &[Line]) {
		let is_declaration = |line: &&Line| {
			matches!(
				line.kind,
				NodeKind::VariableDeclaration | NodeKind::ConstDeclaration
			)
		};
		for line in lines.iter().filter(is_declaration) {
			for node in self.children(line.node) {
				let Some(name) = self.reader.child(node, NodeKind::Name) else {
					continue;
				};
				let symbol = match self.node_kind(node) {
					NodeKind::Variable => Symbol::Variable(self.reader.shape(node, name)),
					_ => Symbol::Constant,
				};
				self.add_local(name, symbol, self.start(name));
			}
		}
	}

	/// The types, the bounds and the values in `Dim`, `Const` and the others.
	fn declaration(&mut self, statement: NodeId) {
		for node in self.children(statement) {
			self.constant_parts(node);
			let Some(name) = self.reader.child(node, NodeKind::Name) else {
				continue;
			};
			let clause = self.reader.child(node, NodeKind::AsClause);
			let type_name = clause.and_then(|id| self.reader.child(id, NodeKind::TypeName));
			let (Some(clause), Some(type_name)) = (clause, type_name) else {
				continue;
			};
			self.type_name(type_name);
			let ty = self.reader.type_name(type_name);
			let is_new = self.reader.has_word(clause, type_name, "New");
			if is_new && self.cannot_be_new(ty) {
				self.report(ProblemKind::NotAClass, type_name);
			}
			let target = self.project.resolve(ty, self.reader.home);
			let can_have_events = match target {
				// The ones of the project are checked with the declarations
				Target::Module(id) => {
					library::module(id).is_none_or(|class| !class.events.is_empty())
				}
				Target::Unknown | Target::Several | Target::Missing | Target::Procedures => true,
				_ => false,
			};
			if !can_have_events && self.reader.has_word(node, name, "WithEvents") {
				self.report(ProblemKind::NoEvents, type_name);
			}
		}
	}

	/// Whether `New` is refused for a type.
	fn cannot_be_new(&self, ty: Type<'a>) -> bool {
		match self.project.resolve(ty, self.reader.home) {
			Target::Module(id) => {
				let module = self.project.at(id);
				// `Alias` only gives another name to the type of a variable
				let is_alias = library::module(id).is_some() && ty.last_name() != module.name;
				module.kind == ModuleKind::Document || !module.is_creatable || is_alias
			}
			// The last ones are reported for another reason
			Target::Unknown | Target::Several | Target::Missing | Target::Procedures => false,
			_ => true,
		}
	}

	/// Reports the public variables with a `Type` of another module, in the module of an object.
	fn public_records(&mut self, statement: NodeId) {
		if !self.kind.is_object() {
			return;
		}
		for node in self.children(statement) {
			let Some(name_node) = self.reader.child(node, NodeKind::Name) else {
				continue;
			};
			let entry = self.module.symbols.get(&self.reader.name(name_node));
			let Some(Symbol::Variable(shape)) = entry
				.filter(|entry| entry.is_public)
				.map(|entry| entry.symbol)
			else {
				continue;
			};
			if let Target::Record(home, _) = self.project.resolve(shape.ty, shape.home)
				&& home != self.reader.home
			{
				self.report(ProblemKind::NotPublic, name_node);
			}
		}
	}

	/// Checks the types after `As` in the parameters and the result of a procedure.
	fn types(&mut self, node: NodeId) {
		let list = self.reader.child(node, NodeKind::ParameterList);
		let parameters = list.map(|list| self.children(list));
		for node in parameters.into_iter().flatten().chain([node]) {
			let clause = self.reader.child(node, NodeKind::AsClause);
			let id = clause.and_then(|clause| self.reader.child(clause, NodeKind::TypeName));
			if let Some(id) = id {
				self.type_name(id);
			}
		}
	}

	/// Reports a type that is not in the project where it should be.
	fn type_name(&mut self, id: NodeId) {
		let ty = self.reader.type_name(id);
		let kind = match self.project.resolve(ty, self.reader.home) {
			Target::Procedures => ProblemKind::ModuleAsValue,
			Target::Several => ProblemKind::AmbiguousInProject,
			Target::Missing => ProblemKind::UnknownType,
			_ => return,
		};
		self.report(kind, id);
	}

	/// A line in `Type`. It can only use a `Type` that is above.
	fn type_member(&mut self, node: NodeId, open_type: u32) {
		self.constant_parts(node);
		let Some(name) = self.reader.child(node, NodeKind::Name) else {
			return;
		};
		let clause = self.reader.child(node, NodeKind::AsClause);
		let type_name = clause.and_then(|clause| self.reader.child(clause, NodeKind::TypeName));
		if let Some(id) = type_name {
			self.type_name(id);
		}
		if let Type::Named(name) = self.reader.shape(node, name).ty
			&& let Some(entry) = self.module.types.get(&name)
			&& let Definition::Record(_) = &entry.definition
			// The one it is in is not complete yet
			&& entry.start >= open_type
			&& let Some(type_name) = type_name
		{
			self.report(ProblemKind::UsedBeforeDeclaration, type_name);
		}
	}

	/// The values of a declaration that must be constant: bounds, lengths, values and defaults.
	fn constant_parts(&mut self, node: NodeId) {
		let mut parts: Vec<_> = self.children(node).collect();
		// `Const` refuses all the functions
		let is_const = self.node_kind(node) == NodeKind::Constant;
		// `Option Base` does not change the arrays in a `Type`
		let lowest = match self.node_kind(node) {
			NodeKind::TypeMember => 0,
			_ => self.reader.lowest_index,
		};
		while let Some(part) = parts.pop() {
			match self.node_kind(part) {
				NodeKind::Name | NodeKind::TypeName => {}
				NodeKind::IndexExpression if !is_const && self.is_constant_function(part) => {
					parts.extend(self.children(part).skip(1));
				}
				NodeKind::ArrayBounds => {
					self.bounds(part, lowest);
					parts.extend(self.children(part));
				}
				NodeKind::IndexExpression => self.report(ProblemKind::ConstantNeeded, part),
				NodeKind::MemberAccess if self.constant_member(part) => {}
				NodeKind::NameExpression => {
					let is_wrong = match self.find(part) {
						Found::Entry(entry) => !entry.symbol.is_constant(),
						Found::Module(_) => true,
						Found::Undeclared => {
							self.report_undeclared(ProblemKind::UndeclaredName, part);
							false
						}
						_ => false,
					};
					if is_wrong {
						self.report(ProblemKind::ConstantNeeded, part);
					}
				}
				_ => parts.extend(self.children(part)),
			}
		}
	}

	/// Checks `Color.Red` or `Module1.Limit`. Returns whether it starts with the name of an `Enum` or
	/// a module.
	fn constant_member(&mut self, access: NodeId) -> bool {
		let mut parts = self.children(access);
		let (Some(base), Some(member)) = (parts.next(), parts.next()) else {
			return false;
		};
		if self.starts_with_enum(access) {
			self.use_enum(self.reader.name(base), &mut vec![access]);
			return true;
		}
		if self.node_kind(base) != NodeKind::NameExpression {
			return false;
		}
		let Found::Module(id) = self.find(base) else {
			return false;
		};
		if let Some(entry) = self.find_in_module(id, member)
			&& !entry.symbol.is_constant()
		{
			self.report(ProblemKind::ConstantNeeded, access);
		}
		true
	}

	/// Whether it calls a function that the editor can replace with its value, such as `Len("a")`.
	fn is_constant_function(&self, call: NodeId) -> bool {
		let Some(function) = self.children(call).next() else {
			return false;
		};
		let name = self.reader.name(function);
		self.node_kind(function) == NodeKind::NameExpression
			&& CONSTANT_FUNCTIONS.iter().any(|known| Name(known) == name)
	}

	/// Reports bounds such as `3 To 1`.
	fn bounds(&mut self, list: NodeId, lowest: i64) {
		for bound in self.children(list) {
			let (first, last) = if self.node_kind(bound) == NodeKind::Range {
				let mut parts = self.children(bound);
				let first = parts.next().and_then(|id| self.number(id));
				(first, parts.next().and_then(|id| self.number(id)))
			} else {
				(Some(lowest), self.number(bound))
			};
			if let (Some(first), Some(last)) = (first, last)
				&& first > last
			{
				self.report(ProblemKind::ReversedBounds, bound);
			}
		}
	}

	/// The value of a number in the code, such as `-1`.
	fn number(&self, mut id: NodeId) -> Option<i64> {
		let mut sign = 1;
		while self.node_kind(id) == NodeKind::Negation {
			sign = -sign;
			id = self.children(id).next()?;
		}
		if self.node_kind(id) != NodeKind::IntegerLiteral {
			return None;
		}
		let digits = self.text(id).trim_end_matches(['%', '&', '^']);
		digits.parse().ok().map(|number: i64| sign * number)
	}

	// Labels

	fn labels(&mut self, lines: &[Line]) {
		let mut labels = HashSet::new();
		for line in lines.iter().filter(|line| line.kind == NodeKind::Label) {
			let name = self.reader.child(line.node, NodeKind::Name);
			let node = name.unwrap_or(line.node);
			if !labels.insert(self.label(node)) {
				self.report(ProblemKind::DuplicateLabel, node);
			}
		}
		for line in lines {
			for node in self.children(line.node) {
				if self.node_kind(node) != NodeKind::LabelReference {
					continue;
				}
				let label = self.label(node);
				let is_special = match line.kind {
					NodeKind::OnErrorStatement => {
						label == Label::Number(0) || self.text(node).starts_with('-')
					}
					NodeKind::ResumeStatement => label == Label::Number(0),
					_ => false,
				};
				if !is_special && !labels.contains(&label) {
					self.report(ProblemKind::MissingLabel, node);
				}
			}
		}
	}

	fn label(&self, node: NodeId) -> Label<'a> {
		let number = self.text(node).trim_end_matches(':').trim_end();
		match number.parse() {
			Ok(number) => Label::Number(number),
			Err(_) => Label::Name(self.reader.name(node)),
		}
	}

	// Statements

	fn statement(&mut self, line: &Line) {
		let mut parts = self.children(line.node);
		match line.kind {
			NodeKind::Attribute | NodeKind::Label | NodeKind::NextClause => return,
			// Their constants are not the ones of the code
			NodeKind::ConstDirective | NodeKind::IfDirective | NodeKind::ElseIfDirective => return,
			NodeKind::VariableDeclaration | NodeKind::ConstDeclaration => {
				self.declaration(line.node);
				return;
			}
			NodeKind::EndClause => {
				let word = self.text(line.node).split_ascii_whitespace().nth(1);
				if word.is_some_and(|word| word.eq_ignore_ascii_case("With")) {
					self.with.pop();
				}
				return;
			}
			NodeKind::CallStatement => {
				let target = parts.next();
				let list = parts.next();
				if let Some(target) = target {
					let has_call = self.start(line.node) != self.start(target);
					let is_list = self.node_kind(target) == NodeKind::IndexExpression;
					let value = self.children(target).nth(1);
					self.value_list = value.filter(|_| is_list && !has_call);
					self.reference(target, Role::Call(list));
				}
			}
			NodeKind::LetStatement => self.one(parts.next(), Role::Let),
			NodeKind::SetStatement => {
				let state = parts.next().map(|id| self.reference(id, Role::Set));
				// What `a(1)` does with the value is only known when it runs, if `a` is an object
				let role = match state {
					Some(State::Value(_)) => Role::Object,
					_ => Role::Value,
				};
				self.one(parts.next(), role);
			}
			NodeKind::LSetStatement | NodeKind::RSetStatement => {
				self.one(parts.next(), Role::Assign);
			}
			NodeKind::MidStatement => {
				let target = parts.next();
				let list = target.and_then(|id| self.reader.child(id, NodeKind::ArgumentList));
				if let Some(list) = list {
					let mut arguments = self.children(list);
					self.one(arguments.next(), Role::Assign);
					self.pending.extend(arguments.map(|id| (id, Role::Value)));
				}
			}
			NodeKind::ForStatement => self.one(parts.next(), Role::For),
			NodeKind::ForEachStatement => {
				let variable = parts.next();
				let source = parts.next().map(|id| self.reference(id, Role::Source));
				let in_array =
					matches!(source, Some(State::Value(shape)) if shape.array != Array::No);
				self.one(variable, Role::ForEach { in_array });
			}
			NodeKind::WithStatement => {
				let state = parts.next().map(|id| self.reference(id, Role::With));
				// The arguments in this line can still use the `With` around it
				self.finish_pending();
				self.with.push(state.unwrap_or(State::Unknown));
			}
			NodeKind::EraseStatement => {
				self.pending
					.extend(parts.by_ref().map(|id| (id, Role::Erase)));
			}
			NodeKind::RedimStatement => {
				for (index, node) in parts.by_ref().enumerate() {
					let is_preserved =
						index == 0 && self.reader.has_word(line.node, node, "Preserve");
					self.redim(node, is_preserved);
				}
			}
			NodeKind::InputStatement | NodeKind::LineInputStatement => {
				self.one(parts.next(), Role::Value);
				self.pending
					.extend(parts.by_ref().map(|id| (id, Role::Assign)));
			}
			NodeKind::GetStatement => {
				let all: Vec<_> = parts.by_ref().collect();
				if let Some((&variable, others)) = all.split_last() {
					self.one(Some(variable), Role::Assign);
					self.pending
						.extend(others.iter().map(|&id| (id, Role::Value)));
				}
			}
			NodeKind::RaiseEventStatement => {
				let (event, list) = (parts.next(), parts.next());
				self.raise_event(line.node, event, list);
			}
			_ => {}
		}
		self.pending.extend(parts.map(|id| (id, Role::Value)));
		self.finish_pending();
	}

	fn one(&mut self, node: Option<NodeId>, role: Role) {
		self.pending.extend(node.map(|id| (id, role)));
	}

	fn redim(&mut self, node: NodeId, is_preserved: bool) {
		let ty = self.reader.child(node, NodeKind::AsClause);
		let Some(target) = self.children(node).next() else {
			return;
		};
		// The last parentheses are the new bounds, not an item of the array
		let mut parts = self.children(target);
		let array = parts.next();
		// The bounds can still use what the name means before this line
		self.pending.extend(parts.map(|id| (id, Role::Value)));
		self.finish_pending();
		if let Some(id) = ty.and_then(|clause| self.reader.child(clause, NodeKind::TypeName)) {
			self.type_name(id);
		}
		if let Some(name) = array.filter(|&id| is_preserved && self.is_undeclared(id)) {
			// There is no array to keep the values of
			self.report_undeclared(ProblemKind::UndeclaredProcedure, name);
		} else if let Some(name) = array.filter(|&id| self.is_new_array(id)) {
			let shape = Shape {
				ty: ty.map_or(Type::Unknown, |clause| self.reader.type_of_clause(clause)),
				home: self.reader.home,
				array: Array::Dynamic,
			};
			self.add_local(name, Symbol::Variable(shape), self.start(name));
		} else {
			self.one(array, Role::ReDim(ty));
		}
	}

	/// Whether `ReDim` declares a variable with this name, because it is only a procedure so far. A
	/// name that the module does not have can be an array of another one.
	fn is_new_array(&self, id: NodeId) -> bool {
		if self.node_kind(id) != NodeKind::NameExpression {
			return false;
		}
		let name = self.reader.name(id);
		if self.locals.contains_key(&name) {
			return false;
		}
		let entry = match self.module.symbols.get(&name) {
			Some(entry) => *entry,
			None if !self.module.has_only_declared() => return false,
			None => match self.project.global(name) {
				Some(Global::One(entry)) => entry,
				Some(Global::Several) => return false,
				// The name of a module or a type
				Some(Global::Type) => return true,
				None => match self.project.module(name) {
					Some(id) => return !self.project.at(id).has_instance,
					None => match self.project.find_in_libraries(name) {
						Some(entry) => entry,
						None => return self.project.knows_all(),
					},
				},
			},
		};
		match entry.symbol {
			Symbol::Procedure(_) => true,
			Symbol::Property(property) => property.read.is_some(),
			_ => false,
		}
	}

	fn raise_event(&mut self, statement: NodeId, event: Option<NodeId>, list: Option<NodeId>) {
		if !self.kind.is_object() {
			self.report(ProblemKind::OnlyInObjects, statement);
			return;
		}
		self.pending.extend(list.map(|id| (id, Role::Value)));
		let Some(event) = event else { return };
		match self.module.events.get(&self.reader.name(event)) {
			Some(&id) => {
				let project = self.project;
				self.arguments(&project.callable(id).parameters, list, event, Kind::Usual);
			}
			// The declaration can have a mistake
			None if !self.module.is_complete => {}
			None => self.report(ProblemKind::UnknownEvent, event),
		}
	}

	// Expressions

	fn finish_pending(&mut self) {
		while let Some((id, role)) = self.pending.pop() {
			self.expression(id, role);
		}
		self.wanted.clear();
	}

	/// Compares an argument with the type of its parameter.
	fn argument(&mut self, id: NodeId, state: State<'a>) {
		// The last ones are the first to be checked
		let Some(index) = self
			.wanted
			.iter()
			.rposition(|(argument, _)| *argument == id)
		else {
			return;
		};
		let (_, wanted) = self.wanted.swap_remove(index);
		let given = match (self.variable, state) {
			(Some(shape), _) => Given::Variable(shape),
			(None, State::Value(shape)) => Given::Value(shape),
			(None, State::Constant) => Given::Constant,
			_ => return,
		};
		self.compare(id, wanted, given);
	}

	fn argument_literal(&mut self, id: NodeId, given: Given<'a>) {
		if let Some(index) = self
			.wanted
			.iter()
			.rposition(|(argument, _)| *argument == id)
		{
			let (_, wanted) = self.wanted.swap_remove(index);
			self.compare(id, wanted, given);
		}
	}

	fn compare(&mut self, id: NodeId, wanted: Wanted<'a>, given: Given<'a>) {
		if let Some(kind) = wanted.refuses(given, self.project) {
			let mut problem = Problem::at(kind, self.reader.tree, id);
			problem.detail = Some(wanted.name.0.to_string());
			self.problems.push(problem);
		}
	}

	fn expression(&mut self, id: NodeId, role: Role) {
		match self.node_kind(id) {
			NodeKind::NameExpression
			| NodeKind::MeExpression
			| NodeKind::IndexExpression
			| NodeKind::MemberAccess
			| NodeKind::DictionaryAccess
			| NodeKind::WithMemberAccess => {
				let state = self.reference(id, role);
				self.argument(id, state);
			}
			NodeKind::TypeName => self.type_name(id),
			NodeKind::AddressOf => {
				if let Some(name) = self
					.children(id)
					.next()
					.filter(|&id| self.is_undeclared(id))
				{
					self.report_undeclared(ProblemKind::UndeclaredProcedure, name);
				}
			}
			NodeKind::AsClause | NodeKind::LabelReference => {}
			NodeKind::Is => {
				let parts = self.children(id);
				self.pending.extend(parts.map(|id| (id, Role::Object)));
			}
			NodeKind::NewExpression => {
				let type_name = self.children(id).next();
				if let Some(type_name) = type_name {
					self.type_name(type_name);
					if self.cannot_be_new(self.reader.type_name(type_name)) {
						self.report(ProblemKind::NotAClass, type_name);
					}
					self.variable = None;
					let shape = Shape {
						ty: self.reader.type_name(type_name),
						home: self.reader.home,
						array: Array::No,
					};
					self.argument(id, State::Value(shape));
				}
			}
			NodeKind::ParenthesizedExpression => {
				let inner = self.children(id).next();
				if let Some(inner) = inner {
					let index = self
						.wanted
						.iter()
						.rposition(|(argument, _)| *argument == id);
					if let Some(index) = index {
						let (_, wanted) = self.wanted.swap_remove(index);
						self.wanted.push((inner, wanted.in_parentheses()));
					}
					self.pending.push((inner, Role::Value));
				}
			}
			NodeKind::NothingLiteral => self.argument_literal(id, Given::Nothing),
			NodeKind::StringLiteral
			| NodeKind::IntegerLiteral
			| NodeKind::FloatLiteral
			| NodeKind::DateLiteral
			| NodeKind::BooleanLiteral => {
				let problem = match role {
					Role::Object => ProblemKind::NotAnObject,
					Role::Source => ProblemKind::NotEnumerable,
					Role::With => ProblemKind::NoMembers,
					Role::Bound => ProblemKind::NotAnArray,
					_ => return self.argument_literal(id, Given::Constant),
				};
				self.report(problem, id);
			}
			_ => {
				let parts = self.children(id);
				self.pending.extend(parts.map(|id| (id, Role::Value)));
			}
		}
	}

	/// What a name means here. Reports it if it is used before its declaration.
	fn find(&mut self, id: NodeId) -> Found<'a> {
		let name = self.reader.name(id);
		let is_local = self.locals.contains_key(&name);
		let own = match is_local {
			true => self.locals.get(&name),
			false => self.module.symbols.get(&name),
		};
		let Some(&entry) = own else {
			return self.find_in_project(name, id);
		};
		// Only constants can be declared after another line at the top of the module
		if entry.start <= self.start(id) {
			return Found::Entry(entry);
		}
		if (is_local || matches!(entry.symbol, Symbol::Constant)) && self.too_early.insert(name) {
			self.report(ProblemKind::UsedBeforeDeclaration, id);
		}
		// A procedure can be below
		match is_local || matches!(entry.symbol, Symbol::Constant) {
			true => Found::Nothing,
			false => Found::Entry(entry),
		}
	}

	/// What a name means when the module does not declare it.
	fn find_in_project(&mut self, name: Name<'a>, id: NodeId) -> Found<'a> {
		if !self.module.has_only_declared() {
			return Found::Nothing;
		}
		let project = self.project;
		let global = project.global(name);
		if let Some(id) = project.module(name) {
			let module = project.at(id);
			if module.kind == ModuleKind::Standard {
				return Found::Module(id);
			}
			if module.has_instance {
				return match global {
					None => Found::Instance(id),
					Some(_) => Found::Nothing,
				};
			}
		}
		match global {
			Some(Global::One(entry)) => Found::Entry(entry),
			Some(Global::Several) => {
				self.report(ProblemKind::AmbiguousInProject, id);
				Found::Nothing
			}
			Some(Global::Type) => Found::Nothing,
			None => self.find_in_libraries(id),
		}
	}

	/// What a name means when the project does not declare it.
	fn find_in_libraries(&self, id: NodeId) -> Found<'a> {
		let project = self.project;
		let text = self.text(id);
		// Excel looks for the value of `[A1]` in the workbook
		if text.starts_with('[') {
			return Found::Nothing;
		}
		// `Left$` and `Left` are two functions
		if let Some(entry) = project.find_in_libraries(Name(text)) {
			return Found::Entry(entry);
		}
		let name = self.reader.name(id);
		if let Some(id) = project.library_module(name) {
			return Found::Module(id);
		}
		let is_known = library::is_language(name)
			|| project.own_name() == Some(name)
			|| project.find_in_libraries(name).is_some()
			|| project.library_type(name).is_some();
		match project.knows_all() && !is_known {
			true => Found::Undeclared,
			false => Found::Nothing,
		}
	}

	/// Whether nothing declares a name, also not as a procedure.
	fn is_undeclared(&self, id: NodeId) -> bool {
		let name = self.reader.name(id);
		self.node_kind(id) == NodeKind::NameExpression
			&& self.module.has_only_declared()
			&& !self.locals.contains_key(&name)
			&& !self.module.symbols.contains_key(&name)
			&& self.project.module(name).is_none()
			&& self.project.global(name).is_none()
			&& matches!(self.find_in_libraries(id), Found::Undeclared)
	}

	/// Reports a name that nothing declares, the first time in a procedure.
	fn report_undeclared(&mut self, kind: ProblemKind, id: NodeId) {
		if self.undeclared.insert(self.reader.name(id)) {
			self.report(kind, id);
		}
	}

	/// A name that nothing declares. It can be a new variable, unless it has arguments or the module
	/// has `Option Explicit`.
	fn use_undeclared(&mut self, id: NodeId, parts: &mut Vec<NodeId>, role: Role) -> State<'a> {
		let list = self.next_list(parts);
		let is_call = parts.is_empty() && matches!(role, Role::Call(_));
		if list.is_some() || is_call {
			self.report_undeclared(ProblemKind::UndeclaredProcedure, id);
		} else if self.module.is_explicit {
			// `VBAProject.Module1`, if the name of the project is not known
			if parts.is_empty() || self.project.own_name().is_some() {
				self.report_undeclared(ProblemKind::UndeclaredName, id);
			}
		}
		// A module with `DefInt A-Z` has other types
		if !self.module.is_explicit && parts.is_empty() && self.reader.default_type == Type::Variant
		{
			self.variable = Some(Shape {
				ty: Type::Variant,
				home: self.reader.home,
				array: Array::No,
			});
		}
		self.use_unknown(id, parts)
	}

	/// The member of a module of procedures. Reports it if there is none.
	fn find_in_module(&mut self, id: ModuleId, name_node: NodeId) -> Option<Entry<'a>> {
		let module = self.project.at(id);
		let name = self.reader.name(name_node);
		// `Left$` and `Left` are two functions
		let text = Name(self.text(name_node));
		let entry = module
			.symbols
			.get(&text)
			.or_else(|| module.symbols.get(&name));
		let entry = entry.copied();
		let entry = entry.filter(|entry| entry.is_public || id == self.reader.home);
		// It can also be the name of an `Enum`, or `VBA.Strings`
		let is_other = module.types.contains_key(&name)
			|| (library::module(id).is_some()
				&& (library::is_language(name) || self.project.is_in_libraries(name)));
		if entry.is_none() && module.is_complete && !is_other {
			self.report(ProblemKind::UnknownMember, name_node);
		}
		entry
	}

	/// A name with its members and arguments. Returns what is known about the result.
	fn reference(&mut self, id: NodeId, role: Role) -> State<'a> {
		// From the last part to the first one, without recursion since there can be many
		let mut parts = Vec::new();
		let mut base = id;
		while matches!(
			self.node_kind(base),
			NodeKind::IndexExpression | NodeKind::MemberAccess | NodeKind::DictionaryAccess
		) {
			parts.push(base);
			match self.children(base).next() {
				Some(first) => base = first,
				None => break,
			}
		}
		let mut subject = base;
		self.variable = None;
		let mut state = match self.node_kind(base) {
			NodeKind::NameExpression => {
				let is_enum = parts
					.last()
					.is_some_and(|&part| self.starts_with_enum(part));
				let found = match is_enum {
					true => Found::Nothing,
					false => self.find(base),
				};
				match found {
					Found::Entry(entry) => self.use_entry(entry, base, &mut parts, role, true),
					Found::Module(id) => State::Procedures(id),
					Found::Instance(id) => State::Value(Shape {
						ty: Type::Module(id),
						home: id,
						array: Array::No,
					}),
					Found::Undeclared => self.use_undeclared(base, &mut parts, role),
					Found::Nothing => self.use_unknown(base, &mut parts),
				}
			}
			NodeKind::MeExpression => {
				if !self.kind.is_object() {
					self.report(ProblemKind::OnlyInObjects, base);
				}
				State::Me
			}
			NodeKind::WithMemberAccess => {
				let object = self.with.last().copied().unwrap_or(State::Unknown);
				match self.children(base).next() {
					Some(name) => {
						subject = name;
						self.member(object, name, base, &mut parts, role)
					}
					None => State::Unknown,
				}
			}
			_ if base == id => {
				// Not a reference, such as `New Collection`
				self.expression(base, role);
				State::Unknown
			}
			_ => {
				self.pending.push((base, Role::Value));
				State::Unknown
			}
		};
		while let Some(part) = parts.pop() {
			let second = self.children(part).nth(1);
			let before = self.variable.take();
			state = match (self.node_kind(part), second) {
				(NodeKind::IndexExpression, Some(list)) => {
					self.argument_values(list, None);
					let is_array = matches!(state, State::Value(shape) if shape.array != Array::No);
					let item = self.item(state, list, subject);
					self.variable = match item {
						State::Value(shape) if is_array => Some(shape),
						_ if self.whole_array.is_some() => self.whole_array.take(),
						// What is in a `Variant` is one too
						_ => before
							.filter(|shape| shape.ty == Type::Variant && shape.array == Array::No),
					};
					item
				}
				(NodeKind::MemberAccess, Some(name)) => {
					let owner = subject;
					subject = name;
					self.member(state, name, owner, &mut parts, role)
				}
				_ => {
					if self.has_no_members(state) {
						self.report(ProblemKind::NoMembers, subject);
					} else if let State::Procedures(_) = state {
						self.report(ProblemKind::ModuleAsValue, subject);
					}
					State::Unknown
				}
			};
		}
		if let Role::Call(Some(list)) = role {
			self.argument_values(list, None);
		}
		self.finish(state, subject, role);
		state
	}

	/// The arguments of a call, or the indexes of an array.
	fn argument_values(&mut self, list: NodeId, function: Option<Name<'a>>) {
		let is_bound =
			function.is_some_and(|name| name == Name("LBound") || name == Name("UBound"));
		for (index, mut argument) in self.children(list).enumerate() {
			if self.node_kind(argument) == NodeKind::NamedArgument {
				match self.children(argument).nth(1) {
					Some(value) => argument = value,
					None => continue,
				}
			}
			let role = match is_bound && index == 0 {
				true => Role::Bound,
				false => Role::Value,
			};
			self.pending.push((argument, role));
		}
	}

	/// The arguments that directly follow a name.
	fn next_list(&self, parts: &[NodeId]) -> Option<NodeId> {
		let part = *parts.last()?;
		let is_list = self.node_kind(part) == NodeKind::IndexExpression;
		self.children(part).nth(1).filter(|_| is_list)
	}

	/// A name that is not a value of the project. It can be the name of an `Enum`.
	fn use_unknown(&mut self, name_node: NodeId, parts: &mut Vec<NodeId>) -> State<'a> {
		let name = self.reader.name(name_node);
		if let Some(list) = self.next_list(parts) {
			parts.pop();
			self.argument_values(list, Some(name));
			return State::Unknown;
		}
		self.use_enum(name, parts)
	}

	/// The first name of a reference, or a member of a module. Takes the arguments of a procedure
	/// from the parts that remain.
	fn use_entry(
		&mut self,
		entry: Entry<'a>,
		name_node: NodeId,
		parts: &mut Vec<NodeId>,
		role: Role,
		is_first: bool,
	) -> State<'a> {
		let list = self.next_list(parts);
		let name = self.reader.name(name_node);
		let is_call = matches!(role, Role::Call(_));
		let is_last = parts.len() == usize::from(list.is_some());
		let mut symbol = entry.symbol;
		// In a function, its name with arguments is a call, and the variable of its result without
		let has_arguments = list.is_some() || (is_call && is_last);
		let is_own = is_first && self.own_name == Some(name);
		if has_arguments && is_own && matches!(symbol, Symbol::Variable(_)) {
			let own = self.module.symbols.get(&name);
			symbol = own.map_or(Symbol::Ambiguous, |entry| entry.symbol);
		}
		match symbol {
			Symbol::Variable(shape) => {
				if is_call && is_last && self.cannot_be_called(shape) {
					self.report(ProblemKind::NotAProcedure, name_node);
					return State::Unknown;
				}
				self.variable = Some(shape);
				State::Value(shape)
			}
			Symbol::Constant => State::Constant,
			Symbol::SharedMember => {
				self.report(ProblemKind::AmbiguousName, name_node);
				State::Unknown
			}
			Symbol::Ambiguous => State::Unknown,
			Symbol::Procedure(_) | Symbol::Property(_) => {
				if let Some(list) = list {
					parts.pop();
					self.argument_values(list, None);
				}
				let given = match role {
					Role::Call(outer) if is_last => list.or(outer),
					_ => list,
				};
				let usage = Usage {
					name_node,
					list: given,
					role: is_last.then_some(role),
				};
				match symbol {
					Symbol::Property(property) => self.use_property(property, usage),
					Symbol::Procedure(id) => self.use_procedure(id, usage),
					_ => State::Unknown,
				}
			}
		}
	}

	/// Whether it starts with the name of an `Enum`, as in `Color.Red`. A variable or a constant of
	/// the module can have the same name, but a procedure or a local variable hides the `Enum`.
	fn starts_with_enum(&self, access: NodeId) -> bool {
		let Some(base) = self.children(access).next() else {
			return false;
		};
		if self.node_kind(access) != NodeKind::MemberAccess
			|| self.node_kind(base) != NodeKind::NameExpression
		{
			return false;
		}
		let name = self.reader.name(base);
		if self.locals.contains_key(&name) {
			return false;
		}
		let symbol = self.module.symbols.get(&name).map(|entry| entry.symbol);
		if self.module.types.contains_key(&name) {
			return !matches!(symbol, Some(Symbol::Procedure(_) | Symbol::Property(_)))
				&& self.enum_members(name).is_some();
		}
		// Another module can also have a variable with this name, but then it is not certain
		let is_only_type = match self.project.global(name) {
			Some(Global::Type) => true,
			Some(_) => false,
			None => {
				self.project.module(name).is_none()
					&& self.project.find_in_libraries(name).is_none()
			}
		};
		symbol.is_none()
			&& is_only_type
			&& self.module.has_only_declared()
			&& self.enum_members(name).is_some()
	}

	fn enum_members(&self, name: Name<'a>) -> Option<&'m HashSet<Name<'a>>> {
		let project = self.project;
		project.enum_members(name, self.reader.home)
	}

	/// `Color.Red`
	fn use_enum(&mut self, name: Name<'a>, parts: &mut Vec<NodeId>) -> State<'a> {
		let Some(&part) = parts.last() else {
			return State::Unknown;
		};
		if !self.starts_with_enum(part) {
			return State::Unknown;
		}
		let Some(members) = self.enum_members(name) else {
			return State::Unknown;
		};
		let member = self.children(part).nth(1);
		let (NodeKind::MemberAccess, Some(member)) = (self.node_kind(part), member) else {
			return State::Unknown;
		};
		parts.pop();
		if members.contains(&self.reader.name(member)) {
			return State::Constant;
		}
		self.report(ProblemKind::UnknownMember, member);
		State::Unknown
	}

	/// Whether `a 1` is refused for a variable. Only an object can have a default procedure.
	fn cannot_be_called(&self, shape: Shape<'a>) -> bool {
		let is_variant = shape.ty == Type::Variant;
		shape.array != Array::No || is_variant || self.is_plain(shape)
	}

	fn use_procedure(&mut self, id: CallableId, usage: Usage) -> State<'a> {
		let project = self.project;
		let callable = project.callable(id);
		let is_plain = callable.result.array != Array::No || self.is_plain(callable.result);
		let is_library = library::module(id.home).is_some();
		if is_library && library::is_special(self.reader.name(usage.name_node)) {
			let parameters = &callable.parameters;
			self.arguments(parameters, usage.list, usage.name_node, Kind::Special);
			return State::Unknown;
		}
		if let Some(role) = usage.role.filter(|role| role.is_assignment()) {
			// The value of a function can have a default property that gets the value
			let is_loop = matches!(role, Role::For | Role::ForEach { .. });
			let is_simple = matches!(role, Role::Let | Role::Set) && is_plain;
			if callable.kind == CallableKind::Sub || is_loop || is_simple {
				self.report(ProblemKind::ProcedureChanged, usage.name_node);
			} else if usage.list.is_some() {
				self.call(callable, usage);
			}
			return State::Unknown;
		}
		if callable.kind == CallableKind::Sub && !matches!(usage.role, Some(Role::Call(_))) {
			self.report(ProblemKind::NoValue, usage.name_node);
			return State::Unknown;
		}
		self.call(callable, usage)
	}

	/// Checks the arguments. Returns the value of the function.
	fn call(&mut self, callable: &Callable<'a>, usage: Usage) -> State<'a> {
		let project = self.project;
		let count = usage.list.map_or(0, |list| self.children(list).count());
		let has_value = callable.kind != CallableKind::Sub;
		let is_library = library::module(callable.result.home).is_some();
		if has_value && callable.parameters.is_empty() && count > 0 {
			// The arguments are for the value of the function, such as an object
			let result = callable.result;
			if result.array != Array::No || self.is_plain(result) {
				self.too_many(usage.list, 0);
				return State::Unknown;
			}
			return match usage.list {
				Some(list) => self.default_item(result, list, usage.name_node),
				None => State::Unknown,
			};
		}
		let has_name = |list| {
			let mut arguments = self.children(list);
			arguments.any(|id| self.node_kind(id) == NodeKind::NamedArgument)
		};
		let is_member = is_library && project.at(callable.result.home).kind == ModuleKind::Class;
		let kind = match callable.is_declare {
			true => Kind::Declare,
			false if is_member && usage.list.is_some_and(has_name) => Kind::Late,
			false => Kind::Usual,
		};
		self.arguments(&callable.parameters, usage.list, usage.name_node, kind);
		match has_value {
			// What a library gives as an `Object` can also be an array
			true if is_library && callable.result.ty == Type::Object => State::Unknown,
			true => State::Value(callable.result),
			false => State::Unknown,
		}
	}

	fn use_property(&mut self, property: Property, usage: Usage) -> State<'a> {
		let project = self.project;
		let get = |id: Option<CallableId>| id.map(|id| project.callable(id));
		let read = get(property.read);
		let is_plain = read.is_some_and(|read| self.is_plain(read.result));
		match usage.role {
			Some(Role::For | Role::ForEach { .. }) => {
				self.report(ProblemKind::WrongLoopVariable, usage.name_node);
				State::Unknown
			}
			Some(role @ (Role::Let | Role::Set)) => {
				let part = match role {
					Role::Set => get(property.set_value),
					_ => get(property.let_value),
				};
				if let Some((_, indexes)) = part.and_then(|part| part.parameters.split_last()) {
					// `a(1) = 2` can also change the value that `Get` returns
					let is_for_value = indexes.is_empty() && read.is_some() && !is_plain;
					if !is_for_value {
						self.arguments(indexes, usage.list, usage.name_node, Kind::Usual);
					}
				} else if read.is_none() || is_plain {
					self.report(ProblemKind::MissingAccessor, usage.name_node);
				} else if role == Role::Let
					&& let Some(read) = read
				{
					self.default_change(read, usage);
				}
				State::Unknown
			}
			Some(role) if role.is_assignment() => State::Unknown,
			Some(Role::Call(_)) => {
				let is_library = property
					.read
					.is_some_and(|id| library::module(id.home).is_some());
				if is_library || read.is_none_or(|read| self.cannot_be_called(read.result)) {
					self.report(ProblemKind::NotAProcedure, usage.name_node);
				}
				State::Unknown
			}
			_ => match read {
				Some(read) => self.call(read, usage),
				None => {
					self.report(ProblemKind::MissingAccessor, usage.name_node);
					State::Unknown
				}
			},
		}
	}

	/// Compares the arguments with the parameters.
	fn arguments(
		&mut self,
		parameters: &[Parameter<'a>],
		list: Option<NodeId>,
		name_node: NodeId,
		callable: Kind,
	) {
		// This was reported, and comparing the names would be slow
		if parameters.len() > MOST_PARAMETERS {
			return;
		}
		let has_list = parameters.last().is_some_and(|last| last.is_list);
		let count = self.problems.len();
		let mut given = vec![false; parameters.len()];
		let arguments = list.map(|list| self.children(list));
		for (position, argument) in arguments.into_iter().flatten().enumerate() {
			match self.node_kind(argument) {
				NodeKind::NamedArgument => {
					let Some(name_node) = self.children(argument).next() else {
						continue;
					};
					let name = self.reader.name(name_node);
					let found = parameters
						.iter()
						.position(|parameter| parameter.name == name && !parameter.is_list);
					match found {
						None => self.report(ProblemKind::UnknownArgument, name_node),
						Some(index) if given[index] && callable != Kind::Late => {
							self.report(ProblemKind::DuplicateArgument, name_node);
						}
						Some(index) => {
							given[index] = true;
							if let Some(value) = self.children(argument).nth(1) {
								self.want(value, &parameters[index], callable, false);
							}
						}
					}
				}
				kind => match given.get_mut(position) {
					Some(given) => {
						*given = kind != NodeKind::OmittedArgument;
						let is_value = list == self.value_list;
						self.want(argument, &parameters[position], callable, is_value);
					}
					None if has_list => {}
					None => {
						self.too_many(list, position);
						return;
					}
				},
			}
		}
		let is_missing = |(parameter, given): (&Parameter, bool)| {
			!given && !parameter.is_optional && !parameter.is_list
		};
		// One of the other mistakes can be the reason why it is missing
		if self.problems.len() == count && parameters.iter().zip(given).any(is_missing) {
			self.report(ProblemKind::MissingArgument, name_node);
		}
	}

	/// Remembers the parameter, until the argument is checked.
	fn want(
		&mut self,
		argument: NodeId,
		parameter: &Parameter<'a>,
		callable: Kind,
		is_value: bool,
	) {
		if !matches!(callable, Kind::Special | Kind::Late)
			&& let Some(wanted) = Wanted::new(parameter, callable == Kind::Declare)
		{
			let wanted = match is_value {
				true => wanted.in_parentheses(),
				false => wanted,
			};
			self.wanted.push((argument, wanted));
		}
	}

	fn too_many(&mut self, list: Option<NodeId>, position: usize) {
		let argument = list.and_then(|list| self.children(list).nth(position));
		if let Some(argument) = argument {
			self.report(ProblemKind::TooManyArguments, argument);
		}
	}

	/// `a(1)`
	fn item(&mut self, state: State<'a>, list: NodeId, subject: NodeId) -> State<'a> {
		let count = self.children(list).count();
		match state {
			State::Constant => {
				self.report(ProblemKind::NotAnArray, subject);
				State::Unknown
			}
			State::Value(shape) => match shape.array {
				Array::No => {
					if self.is_plain(shape) {
						self.report(ProblemKind::NotAnArray, subject);
						return State::Unknown;
					}
					self.default_item(shape, list, subject)
				}
				// `a()` is the whole array
				_ if count == 0 => {
					self.whole_array = Some(shape);
					State::Unknown
				}
				Array::Fixed(dimensions) if count != dimensions => {
					self.report(ProblemKind::WrongDimensions, subject);
					State::Unknown
				}
				_ => State::Value(Shape {
					array: Array::No,
					..shape
				}),
			},
			State::Procedures(_) => {
				self.report(ProblemKind::ModuleAsValue, subject);
				State::Unknown
			}
			State::Unknown | State::Me => State::Unknown,
		}
	}

	/// The class of a library that an object has.
	fn library_class(&self, shape: Shape<'a>) -> Option<&'m Module<'a>> {
		let project = self.project;
		match project.resolve(shape.ty, shape.home) {
			Target::Module(id) if shape.array == Array::No && library::module(id).is_some() => {
				Some(project.at(id))
			}
			_ => None,
		}
	}

	/// `a(1)`, where `a` is an object: the arguments are for its default member.
	fn default_item(&mut self, shape: Shape<'a>, list: NodeId, subject: NodeId) -> State<'a> {
		let Some(class) = self.library_class(shape) else {
			return State::Unknown;
		};
		let project = self.project;
		let read = match class.default_member {
			Some(Symbol::Property(property)) => property.read,
			Some(Symbol::Procedure(id)) => Some(id),
			_ => None,
		};
		match read.map(|id| project.callable(id)) {
			Some(read) if read.parameters.is_empty() => {
				// The default member can be an object that has one too
				if self.is_plain(read.result) {
					self.too_many(Some(list), 0);
				}
				State::Unknown
			}
			Some(read) => {
				self.arguments(&read.parameters, Some(list), subject, Kind::Usual);
				State::Value(read.result)
			}
			None => State::Unknown,
		}
	}

	/// `a = 1`, where `a` is a property that gives an object: the value is for its default member.
	fn default_change(&mut self, read: &Callable<'a>, usage: Usage) {
		let Some(class) = self.library_class(read.result) else {
			return;
		};
		// The arguments can be for the property or for the object
		if usage.list.is_some() {
			return;
		}
		let cannot_change = match class.default_member {
			Some(Symbol::Property(property)) => {
				let read = property.read.map(|id| self.project.callable(id));
				property.let_value.is_none()
					&& read.is_some_and(|read| {
						let mut parameters = read.parameters.iter();
						self.is_plain(read.result)
							|| parameters.any(|other| !other.is_optional && !other.is_list)
					})
			}
			_ => false,
		};
		if cannot_change {
			self.report(ProblemKind::MissingAccessor, usage.name_node);
		}
	}

	fn has_no_members(&self, state: State<'a>) -> bool {
		match state {
			State::Constant => true,
			State::Value(shape) => {
				let class = self.project.class(shape);
				shape.array != Array::No || matches!(class, Class::Simple | Class::Enum)
			}
			State::Unknown | State::Me | State::Procedures(_) => false,
		}
	}

	/// `a.b`
	fn member(
		&mut self,
		state: State<'a>,
		name_node: NodeId,
		owner: NodeId,
		parts: &mut Vec<NodeId>,
		role: Role,
	) -> State<'a> {
		if self.has_no_members(state) {
			self.report(ProblemKind::NoMembers, owner);
			return State::Unknown;
		}
		let name = self.reader.name(name_node);
		let project = self.project;
		match state {
			State::Me => self.member_of_object(self.reader.home, name_node, parts, role),
			State::Procedures(id) => match self.find_in_module(id, name_node) {
				Some(entry) => self.use_entry(entry, name_node, parts, role, false),
				None => self.enum_of_module(id, name, parts),
			},
			State::Value(shape) => match project.resolve(shape.ty, shape.home) {
				Target::Module(id) => self.member_of_object(id, name_node, parts, role),
				Target::Record(home, entry) => {
					let Definition::Record(members) = &entry.definition else {
						return State::Unknown;
					};
					match members.get(&name) {
						Some(shape) => {
							self.variable = Some(*shape);
							State::Value(*shape)
						}
						// The line of the member can have a mistake
						None if !project.at(home).is_complete => State::Unknown,
						None => {
							self.report(ProblemKind::UnknownMember, name_node);
							State::Unknown
						}
					}
				}
				_ => State::Unknown,
			},
			_ => State::Unknown,
		}
	}

	/// `Module1.Color.Red`
	fn enum_of_module(
		&mut self,
		id: ModuleId,
		name: Name<'a>,
		parts: &mut Vec<NodeId>,
	) -> State<'a> {
		let module = self.project.at(id);
		let Some(entry) = module.types.get(&name) else {
			return State::Unknown;
		};
		let Some(&part) = parts.last() else {
			return State::Unknown;
		};
		let member = self.children(part).nth(1);
		if let (Definition::Enum(members), NodeKind::MemberAccess, Some(member)) =
			(&entry.definition, self.node_kind(part), member)
			&& module.is_complete
			&& entry.is_public
		{
			parts.pop();
			if members.contains(&self.reader.name(member)) {
				return State::Constant;
			}
			self.report(ProblemKind::UnknownMember, member);
		}
		State::Unknown
	}

	/// A member of a class, a document or a form. The last two have other members, which their module
	/// does not declare.
	fn member_of_object(
		&mut self,
		id: ModuleId,
		name_node: NodeId,
		parts: &mut Vec<NodeId>,
		role: Role,
	) -> State<'a> {
		let module = self.project.at(id);
		let entry = module.symbols.get(&self.reader.name(name_node)).copied();
		if let Some(entry) = entry.and_then(|entry| self.visible_part(entry)) {
			let state = self.use_entry(entry, name_node, parts, role, false);
			// A public variable of an object is a property
			self.variable = None;
			return state;
		}
		if module.kind == ModuleKind::Class && module.is_complete {
			self.report(ProblemKind::UnknownMember, name_node);
		}
		State::Unknown
	}

	/// What can follow an object, or `Me`: the public members and those with `Friend`.
	fn visible_part(&self, entry: Entry<'a>) -> Option<Entry<'a>> {
		let is_visible = |id: &CallableId| !self.project.callable(*id).is_private;
		let symbol = match entry.symbol {
			Symbol::Constant | Symbol::SharedMember => return None,
			Symbol::Procedure(id) => {
				return is_visible(&id).then_some(entry);
			}
			Symbol::Property(parts) => {
				let parts = Property {
					read: parts.read.filter(is_visible),
					let_value: parts.let_value.filter(is_visible),
					set_value: parts.set_value.filter(is_visible),
				};
				let all = [parts.read, parts.let_value, parts.set_value];
				if all.iter().all(Option::is_none) {
					return None;
				}
				Symbol::Property(parts)
			}
			Symbol::Variable(_) if !entry.is_public => return None,
			symbol => symbol,
		};
		Some(Entry { symbol, ..entry })
	}

	/// Checks what the statement does with the whole reference.
	fn finish(&mut self, state: State<'a>, subject: NodeId, role: Role) {
		let problem = match state {
			State::Unknown => None,
			State::Procedures(_) => Some(ProblemKind::ModuleAsValue),
			State::Me => (role == Role::Set).then_some(ProblemKind::ConstantChanged),
			State::Constant => match role {
				_ if role.is_assignment() => Some(ProblemKind::ConstantChanged),
				Role::Object => Some(ProblemKind::NotAnObject),
				Role::Call(_) => Some(ProblemKind::NotAProcedure),
				Role::Bound => Some(ProblemKind::NotAnArray),
				Role::Source => Some(ProblemKind::NotEnumerable),
				Role::With => Some(ProblemKind::NoMembers),
				_ => None,
			},
			State::Value(shape) => self.misuse(shape, role),
		};
		if let Some(kind) = problem {
			self.report(kind, subject);
		}
	}

	/// What is wrong with a value or a variable of this type in this place.
	fn misuse(&self, shape: Shape<'a>, role: Role) -> Option<ProblemKind> {
		let class = self.project.class(shape);
		let is_array = shape.array != Array::No;
		let is_plain = matches!(class, Class::Simple | Class::Record | Class::Enum);
		// A `Variant` can hold an array
		let can_be_array =
			is_array || class == Class::Variant || matches!(shape.ty, Type::Unknown | Type::Any);
		let (is_wrong, problem) = match role {
			Role::Value | Role::Assign | Role::Call(_) => return None,
			Role::Object | Role::Set => (is_array || is_plain, ProblemKind::NotAnObject),
			Role::Let => (
				matches!(shape.array, Array::Fixed(_)),
				ProblemKind::ArrayChanged,
			),
			Role::For => {
				let is_wrong = match shape.ty {
					Type::Simple(name) => name == Name("String") || name == Name("Boolean"),
					_ => matches!(class, Class::Object | Class::Record),
				};
				(is_array || is_wrong, ProblemKind::WrongLoopVariable)
			}
			Role::ForEach { in_array } => {
				let is_variant = class == Class::Variant || shape.ty == Type::Unknown;
				let is_wrong = is_array || is_plain || (in_array && !is_variant);
				(is_wrong, ProblemKind::WrongLoopVariable)
			}
			Role::Source => {
				let is_wrong = match is_array {
					true => class == Class::Record,
					false => is_plain,
				};
				(is_wrong, ProblemKind::NotEnumerable)
			}
			Role::With => (
				is_array || matches!(class, Class::Simple | Class::Enum),
				ProblemKind::NoMembers,
			),
			Role::Bound | Role::Erase if !can_be_array => (true, ProblemKind::NotAnArray),
			Role::Bound => return None,
			Role::Erase => (shape.array == Array::List, ProblemKind::FixedArray),
			Role::ReDim(_) if !can_be_array => (true, ProblemKind::NotAnArray),
			Role::ReDim(clause) => match (shape.array, clause) {
				(Array::Fixed(_) | Array::List, _) => (true, ProblemKind::FixedArray),
				(Array::Dynamic, Some(clause)) => {
					let new = Shape {
						ty: self.reader.type_of_clause(clause),
						home: self.reader.home,
						array: Array::Dynamic,
					};
					let is_same = self.project.is_same_type(new, shape);
					(!is_same, ProblemKind::OtherType)
				}
				_ => return None,
			},
		};
		is_wrong.then_some(problem)
	}
}

/// What the arguments are for.
#[derive(Clone, Copy, PartialEq, Eq)]
enum Kind {
	Usual,
	Declare,
	/// A function that is a word of the language. The types in the library don't say what it accepts.
	Special,
	/// A member of a library, with names before some arguments. Excel only compares the names before
	/// the code runs.
	Late,
}

/// How a procedure or a property is used.
#[derive(Clone, Copy)]
struct Usage {
	name_node: NodeId,
	/// The arguments.
	list: Option<NodeId>,
	/// What the statement does with it, unless a member follows.
	role: Option<Role>,
}

#[derive(Clone, Copy, Debug, PartialEq, Eq, Hash)]
enum Label<'a> {
	/// The number of a line, where `010` is the same as `10`.
	Number(u64),
	Name(Name<'a>),
}
