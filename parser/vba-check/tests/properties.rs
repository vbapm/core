//! What must be true for the checks of any text, on random and damaged code.

mod files;

use std::collections::HashSet;
use std::num::NonZeroUsize;
use std::time::{Duration, Instant};

use files::libraries;
use vba_check::{File, ModuleKind, Problem, ProblemKind, Surroundings, check, check_project};
use vba_syntax::parse;

/// Repeatable random numbers (xorshift).
struct Random(u64);

impl Random {
	fn below(&mut self, limit: usize) -> usize {
		self.0 ^= self.0 << 13;
		self.0 ^= self.0 >> 7;
		self.0 ^= self.0 << 17;
		(self.0 % limit as u64) as usize
	}
}

const KINDS: [ModuleKind; 4] = [
	ModuleKind::Standard,
	ModuleKind::Class,
	ModuleKind::Document,
	ModuleKind::Form,
];

/// Panics if a position is wrong.
#[track_caller]
fn check_positions(code: &str, kind: ModuleKind) -> Vec<Problem> {
	let tree = parse(code).unwrap();
	let problems = check(code, &tree, kind);
	assert_positions(code, &problems);
	problems
}

#[track_caller]
fn assert_positions(code: &str, problems: &[Problem]) {
	let mut start = 0;
	for problem in problems {
		let text = code.get(problem.start as usize..problem.end as usize);
		assert!(text.is_some(), "{problem:?} in {code:?}");
		assert!(problem.start >= start, "wrong order in {code:?}");
		start = problem.start;
		assert!(!problem.message(code).is_empty());
	}
}

/// Panics if a position is wrong, or if several threads find something else than one.
#[track_caller]
fn check_threads(files: &[File], surroundings: &Surroundings) -> Vec<Problem> {
	let mut reports = [1, 2, 8].map(|threads| {
		let reports = check_project(files, surroundings, NonZeroUsize::new(threads).unwrap());
		assert_eq!(reports.len(), files.len());
		let problems = reports.into_iter().map(|report| report.problems);
		problems.collect::<Vec<_>>()
	});
	assert_eq!(reports[0], reports[1], "{files:?}");
	assert_eq!(reports[0], reports[2], "{files:?}");
	for (file, problems) in files.iter().zip(&reports[0]) {
		assert_positions(file.code, problems);
	}
	std::mem::take(&mut reports[0])
		.into_iter()
		.flatten()
		.collect()
}

/// Lines that are correct on their own, so that most of the code reaches the checks.
const HEAD: &[&str] = &[
	"Dim a",
	"Dim a() As Long, b As String",
	"Public c(3) As Long",
	"Const k = 1",
	"Private Const m = k + a",
	"Type T\nx As Long\ny As U\nEnd Type",
	"Private Type U\nx(2) As T\nEnd Type",
	"Enum E\nr\ng = k\nEnd Enum",
	"Enum F\nr\nEnd Enum",
	"Event V(a, b)",
	"Private Declare PtrSafe Sub d Lib \"l\" (ByVal a, b As Any)",
	"Implements I",
	"Dim WithEvents w As W",
	"Dim WithEvents w As Long",
	"Option Base 1",
	"Option Private Module",
	"Dim c(3 To 1, 2), n() As String",
	"DefInt A-Z",
	"#If VBA7 Then",
	"#Else",
	"#End If",
];

const PROCEDURES: &[(&str, &str)] = &[
	("Sub p()", "End Sub"),
	("Private Sub q(a, Optional b)", "End Sub"),
	("Function f(ParamArray a()) As Long", "End Function"),
	("Public Function g() As T", "End Function"),
	("Function h() As Long()", "End Function"),
	("Friend Property Get z(i) As E", "End Property"),
	("Property Let z(i, ByVal v As E)", "End Property"),
	("Property Set z(v As Object)", "End Property"),
	("Property Let z()", "End Property"),
	("Sub s(ByVal x As U, Optional y As T)", "End Sub"),
	("Sub t(a As Long, b As String)", "End Sub"),
];

const LINES: &[&str] = &[
	"Dim {}",
	"Dim {}(3) As T",
	"Static {} As New E",
	"Const {} = {}",
	"{} = {}",
	"c({}) = {}",
	"ReDim n(2) As Long",
	"Set {} = {}",
	"Let {}({}) = {}",
	"{}.{} = {}.{}({}).{}",
	"{} {}, {}",
	"t {}, {}",
	"Call {}({}, b:={})",
	"{} a:={}, a:={}",
	"With {}",
	".{} = .{}(.{})",
	"End With",
	"For {} = {} To {}",
	"For Each {} In {}",
	"Next",
	"ReDim Preserve {}({} To 1) As Long",
	"Erase {}, {}",
	"Debug.Print UBound({}), LBound({}, 1), {} Is {}",
	"RaiseEvent {}({})",
	"{}:",
	"10",
	"GoTo {}",
	"On Error GoTo 10",
	"Resume {}",
	"Get #1, , {}",
	"Line Input #1, {}",
	"Mid({}, 1) = {}",
	"LSet {} = {}",
	"Set {} = New {}",
	"If {} Then {} Else {} = 1",
	"Me.{} = Me.{}({})",
	"{}!{} = {}",
];

const NAMES: &[&str] = &[
	"a", "b", "c", "k", "m", "r", "x", "d", "p", "q", "f", "g", "h", "z", "w", "T", "U", "E", "F",
	"V", "Me", "[a]", "É", "1", "\"s\"", "a(1)", "g.x", "E.r", "",
];

/// Lines about the other modules of a project.
const HEAD_OF_PROJECT: &[&str] = &[
	"Attribute VB_PredeclaredId = True",
	"Implements A",
	"Implements K",
	"Dim WithEvents o As K",
	"Dim o As K",
	"Public o As New A",
	"Public Const n = k",
	"Public x As A.T",
	"Public Enum K\nr\nEnd Enum",
	"Private Sub K_p()\nEnd Sub",
	"Private Sub A_p(a)\nEnd Sub",
	"Private Function K_f() As Long\nEnd Function",
	"Private Sub o_V(a)\nEnd Sub",
];

const NAMES_IN_PROJECT: &[&str] = &[
	"A",
	"K",
	"o",
	"A.f",
	"A.k",
	"K.p",
	"o.c",
	"o.g.x",
	"A.E.r",
	"Sheets",
	"Sheets(1)",
	"ActiveCell",
	"VBA.Left",
	"Left$",
	"Excel.Range",
	"VBA",
	"xlUp",
	"ThisWorkbook.Names",
];

fn random_module(random: &mut Random, is_project: bool) -> String {
	let pick = |random: &mut Random, usual: &[&'static str], more: &[&'static str]| {
		let count = if is_project { more.len() } else { 0 };
		let index = random.below(usual.len() + count);
		*usual
			.get(index)
			.unwrap_or_else(|| &more[index - usual.len()])
	};
	let mut code = String::new();
	for _ in 0..random.below(6) {
		code += pick(random, HEAD, HEAD_OF_PROJECT);
		code += "\n";
	}
	for _ in 0..random.below(4) {
		let (first, last) = PROCEDURES[random.below(PROCEDURES.len())];
		code += first;
		code += "\n";
		for _ in 0..random.below(5) {
			let line = LINES[random.below(LINES.len())];
			for (index, part) in line.split("{}").enumerate() {
				if index > 0 {
					code += pick(random, NAMES, NAMES_IN_PROJECT);
				}
				code += part;
			}
			code += "\n";
		}
		code += last;
		code += "\n";
	}
	code
}

#[test]
fn random_modules_are_accepted() {
	let mut random = Random(0x2026_1231);
	for _ in 0..60_000 {
		let code = random_module(&mut random, false);
		check_positions(&code, KINDS[random.below(KINDS.len())]);
	}
}

#[test]
fn random_projects_are_accepted() {
	let mut random = Random(0x2026_1230);
	let all = libraries(&["VBA", "Excel", "stdole", "Office"]);
	let mut found = HashSet::new();
	for _ in 0..8_000 {
		let modules: Vec<_> = (0..1 + random.below(4))
			.map(|_| random_module(&mut random, true))
			.collect();
		let files: Vec<_> = modules
			.iter()
			.map(|code| File {
				// Two modules can have the same name
				name: ["A", "K", "o", "B", "a", "I"][random.below(6)],
				code,
				kind: KINDS[random.below(KINDS.len())],
			})
			.collect();
		let surroundings = Surroundings {
			libraries: [&[][..], &all][random.below(2)],
			project_name: [None, Some("P"), Some("K")][random.below(3)],
			has_all_modules: random.below(2) == 0,
			..Surroundings::default()
		};
		let problems = check_threads(&files, &surroundings);
		found.extend(problems.iter().map(|problem| problem.kind));
	}
	// The random code is only useful if it reaches the checks. There are never 60 parameters
	let missing: Vec<_> = ProblemKind::ALL
		.iter()
		.filter(|kind| !found.contains(kind))
		.collect();
	assert!(missing.len() <= 1, "never found: {missing:?}");
}

#[test]
fn large_projects_take_linear_time() {
	let slowest = Duration::from_secs(5);
	let count = 2_000;
	// Each module uses the names of the others, and all of them have some of the same ones
	for part in [
		"Public Sub s()\nEnd Sub\nSub p@()\ns\np1\nM1.p1\nEnd Sub\n",
		"Public Enum E\nr\nEnd Enum\nPublic Const c@ = c1\nDim a(c2), x As E\n",
		"Implements M1\nPrivate Sub M1_s()\nEnd Sub\nPublic Sub s()\nEnd Sub\n",
		"Event e(a)\nDim WithEvents o As M1\nPrivate Sub o_e(a)\no.s\nEnd Sub\nSub s()\nEnd Sub",
		"Declare PtrSafe Sub d Lib \"l\" (a, b)\nPublic Type T@\nx As T1\nEnd Type\nSub p()\nd 1, 2\nEnd Sub",
	] {
		let modules: Vec<_> = (0..count)
			.map(|number| {
				let code = part.replace('@', &number.to_string());
				(format!("M{number}"), code)
			})
			.collect();
		for kind in [ModuleKind::Standard, ModuleKind::Class] {
			let files: Vec<_> = modules
				.iter()
				.map(|(name, code)| File { name, code, kind })
				.collect();
			let start = Instant::now();
			check_threads(&files, &Surroundings::default());
			let time = start.elapsed();
			assert!(time < slowest, "{time:?} for {part:?}");
		}
	}
	// One large interface or class that many modules use
	let numbered = |part: &str| -> String {
		(0..count)
			.map(|number| part.replace('@', &number.to_string()))
			.collect()
	};
	let class = numbered("Event e@()\n") + &numbered("Public Sub s@()\nEnd Sub\n");
	let user = numbered("Private Sub M_s@()\nEnd Sub\nPrivate Sub o_e@()\no.s@\nEnd Sub\n");
	let user = format!("Implements M\nPrivate WithEvents o As M\n{user}");
	let mut files = vec![File {
		name: "M",
		code: &class,
		kind: ModuleKind::Class,
	}];
	let names: Vec<_> = (0..20).map(|number| format!("N{number}")).collect();
	files.extend(names.iter().map(|name| File {
		name,
		code: &user,
		kind: ModuleKind::Class,
	}));
	let start = Instant::now();
	assert_eq!(check_threads(&files, &Surroundings::default()), []);
	assert!(start.elapsed() < slowest, "{:?}", start.elapsed());
}

#[test]
fn unusual_files_take_linear_time() {
	let size = 200_000;
	let slowest = Duration::from_secs(5);
	let numbered = |part: &str| -> String {
		(0..size / (part.len() + 4))
			.map(|number| part.replace('@', &number.to_string()))
			.collect()
	};
	for part in [
		"a.",
		"a(",
		"a(1)",
		"a.b(1)",
		"-",
		"a,",
		"f a,",
		"a:=1,",
		"With a\n",
		"With .a\n",
		"Dim a\n",
		"Dim a@\n",
		"Dim a@: a@ = 1\n",
		"a@:\n",
		"a@: GoTo a@\n",
		"GoTo a@\n",
		"Sub a@()\nEnd Sub\n",
		"Sub a()\nEnd Sub\n",
		"Property Get a@()\nEnd Property\n",
		"Property Let a(v)\nEnd Property\n",
		"Type T@\nx As T\nEnd Type\n",
		"Enum E@\nx\nEnd Enum\n",
		"Enum E@\nx@\nEnd Enum\n",
		"Const a@ = 1\n",
		"Const a = a + 1\n",
		"Event E@(a)\n",
		"Option Base 1\n",
		"Dim a(1 To 2, ",
	] {
		for before in ["", "Sub p(a, b)\n", "Sub p(a, b)\nx = ", "Function f()\nf "] {
			let code = format!("{before}{}\nEnd Sub", numbered(part));
			let start = Instant::now();
			check_positions(&code, ModuleKind::Class);
			let time = start.elapsed();
			assert!(time < slowest, "{time:?} for {part:?} after {before:?}");
		}
	}
	// Many names in many other places
	let constants = numbered("Const a@ = 1\n");
	let types = numbered("Enum E@\na@\nEnd Enum\n");
	check_positions(&(constants + &types), ModuleKind::Standard);
	let parameters = numbered("a@, ") + "b";
	let named = numbered("a@:=1, ") + "b:=1";
	let code = format!("Sub p({parameters})\nEnd Sub\nSub q()\np {named}\nEnd Sub");
	let start = Instant::now();
	check_positions(&code, ModuleKind::Standard);
	assert!(start.elapsed() < slowest);
}

#[test]
fn names_of_kinds_are_unique() {
	let kinds = ProblemKind::ALL.iter().map(|kind| kind.name());
	let mut names: Vec<_> = kinds.collect();
	names.sort_unstable();
	names.dedup();
	assert_eq!(names.len(), ProblemKind::ALL.len());
}
