//! What must be true for the tree of any text, checked on random and damaged code.

mod common;

use std::time::{Duration, Instant};

use common::Random;
use vba_syntax::{BlockKind, Constants, NodeKind, SyntaxTree, parse, parse_declarations};

/// Panics if a position or a relation is wrong in the tree of a module or a declaration file.
/// Returns the one of the module.
#[track_caller]
fn check(code: &str) -> SyntaxTree {
	check_tree(
		code,
		&parse_declarations(code, &Constants::default()).unwrap(),
	);
	let tree = parse(code).unwrap();
	check_tree(code, &tree);
	tree
}

#[track_caller]
fn check_tree(code: &str, tree: &SyntaxTree) {
	let mut end = 0;
	for statement in tree.statements() {
		let node = tree.node(statement.node);
		assert!(
			node.start >= end,
			"statements in the wrong order in {code:?}"
		);
		end = node.end;
	}
	for node in tree.nodes() {
		// Also checks that no character is cut in half
		assert!(code.get(node.start as usize..node.end as usize).is_some());
	}
	for statement in tree.statements() {
		let mut open = vec![statement.node];
		while let Some(id) = open.pop() {
			let parent = *tree.node(id);
			let mut before = parent.start;
			for child in tree.children(id) {
				assert!(child < id, "a node is before its child in {code:?}");
				let node = tree.node(child);
				assert!(
					node.start >= before && node.end <= parent.end,
					"{node:?} is not in {parent:?} in {code:?}"
				);
				before = node.end;
				open.push(child);
			}
		}
	}
	let mut start = 0;
	for error in tree.errors() {
		assert!(code.get(error.start as usize..error.end as usize).is_some());
		assert!(
			error.start >= start,
			"errors in the wrong order in {code:?}"
		);
		start = error.start;
	}
	for (index, block) in tree.blocks().iter().enumerate() {
		assert!(block.parent.is_none_or(|parent| parent.index() < index));
		assert!(block.end.is_none_or(|end| end > block.start));
	}
}

const PARTS: &[&str] = &[
	"\n",
	"\n",
	"\n",
	"\n",
	":",
	" _\n",
	"'x",
	"Rem x",
	"a",
	"b",
	"a.b",
	".c",
	"!d",
	" .c",
	"[e f]",
	"1",
	"\"s\"",
	"#1/2/2026#",
	"#1",
	"#",
	"(",
	")",
	"(1)",
	",",
	";",
	":=",
	"=",
	"+",
	"-",
	"&",
	"^",
	"a$",
	"a&",
	"Not",
	"And",
	"Is",
	"Like",
	"New",
	"TypeOf",
	"AddressOf",
	"ByVal",
	"Me",
	"Nothing",
	"If",
	"Then",
	"Else",
	"ElseIf",
	"End If",
	"If a Then",
	"If a Then b",
	"Select Case",
	"Case",
	"Case 1",
	"Case Else",
	"End Select",
	"For",
	"Each",
	"In",
	"To",
	"Step",
	"For i = 1 To 2",
	"Next",
	"Next i",
	"Do",
	"Loop",
	"While",
	"Until",
	"Wend",
	"With",
	"With a",
	"End With",
	"End",
	"Exit",
	"Exit For",
	"GoTo",
	"On",
	"Error",
	"Resume",
	"Sub",
	"Sub A()",
	"End Sub",
	"Function F()",
	"End Function",
	"Property Get",
	"Property Let P(v)",
	"End Property",
	"Private",
	"Public",
	"Static",
	"Dim",
	"As",
	"As Long",
	"Const",
	"Type",
	"Type T",
	"End Type",
	"Enum",
	"Enum E",
	"End Enum",
	"Declare",
	"Lib",
	"Event",
	"Class",
	"Class C",
	"End Class",
	"Module",
	"Module M",
	"End Module",
	"Alias",
	"Public ReadOnly",
	"Implements",
	"Option",
	"DefInt",
	"Attribute",
	"ReDim",
	"Preserve",
	"Erase",
	"Open",
	"Close",
	"Print",
	"Print #1,",
	"Write",
	"Input",
	"Line",
	"Get",
	"Put",
	"Seek",
	"Lock",
	"Name",
	"Width",
	"Mid",
	"Call",
	"Set",
	"Let",
	"Debug.Print",
	"RaiseEvent",
	"#If",
	"#If 1 Then",
	"#If 0 Then",
	"#ElseIf",
	"#Else",
	"#End If",
	"#Const a = 1",
	"VERSION",
	"BEGIN",
	"END",
	"é",
	"😊",
	"~",
	"\0",
];

#[test]
fn random_code_is_accepted() {
	let mut random = Random(0x2026_1231);
	for _ in 0..100_000 {
		let count = random.below(25);
		let mut code = String::new();
		for _ in 0..count {
			code += PARTS[random.below(PARTS.len())];
			if random.below(4) > 0 {
				code += " ";
			}
		}
		check(&code);
	}
}

/// What a damaged line can do to the procedures after it.
#[test]
fn procedures_are_found_after_random_code() {
	let mut random = Random(7);
	for _ in 0..50_000 {
		let count = random.below(6);
		let parts: Vec<_> = (0..count)
			.map(|_| PARTS[random.below(PARTS.len())])
			// Directives can turn the rest of the file off
			.filter(|part| !part.starts_with('#') && !part.contains('_'))
			.collect();
		let code = format!(
			"Sub A()\n{}\nEnd Sub\nSub Last()\nEnd Sub\n",
			parts.join(" ")
		);
		let tree = check(&code);
		let last = tree.procedures(&code).last().map(|(_, name)| name);
		assert_eq!(last, Some("Last"), "{code:?}");
		assert!(
			tree.blocks()
				.iter()
				.all(|block| block.kind != BlockKind::Sub || block.parent.is_none())
		);
	}
}

#[test]
fn unusual_files_take_linear_time() {
	let size = 400_000;
	let slowest = Duration::from_secs(5);
	for part in [
		"(",
		"a(",
		"a (",
		"a.",
		"a!",
		"-",
		"Not ",
		"a+",
		"a^",
		"a,",
		"f ,",
		"a:",
		":",
		"1 ",
		"Else ",
		"If a Then ",
		"If a Then:",
		"If a Then b Else ",
		"If a Then\n",
		"End If\n",
		"Else\n",
		"Do\n",
		"Loop\n",
		"Do:",
		"Next\n",
		"For i=1 To 2:",
		"Next i,",
		"Sub A()\n",
		"End Sub\n",
		"Public ",
		"Type T\n",
		"Enum E\n",
		"Class C\n",
		"End Class\n",
		"Class C\nSub A()\n",
		"Case 1\n",
		"Select Case a\n",
		"#If 1 Then\n",
		"#If 0 Then\n",
		"#Else\n",
		"#End If\n",
		"#If 1 Then\nDo\n#Else\nDo\n#End If\n",
		"#Const a = a + 1\n",
		"New ",
		"TypeOf ",
		"Print ",
		"Exit Do\n",
		"VERSION\n",
		"Begin\n",
		"Dim a(",
		"a _\n",
	] {
		for before in ["", "Sub A()\n", "Sub A()\nx = ", "VERSION 5.00\nBegin\n"] {
			let code = format!("{before}{}", part.repeat(size / part.len() / 4));
			let start = Instant::now();
			check(&code);
			let time = start.elapsed();
			assert!(time < slowest, "{time:?} for {part:?} after {before:?}");
		}
	}
	// Blocks that are open while many others are searched
	let mix = format!(
		"Sub A()\n{}{}",
		"Do\n".repeat(50_000),
		"Next\nEnd If\n".repeat(50_000)
	);
	check(&mix);
	let mix = format!(
		"Sub A()\n{}{}",
		"Do\n".repeat(50_000),
		"#If 1 Then\n#End If\n".repeat(50_000)
	);
	check(&mix);
}

#[test]
fn names_of_kinds_are_unique() {
	let kinds = NodeKind::ALL.iter().map(|kind| kind.name());
	let mut names: Vec<_> = kinds.collect();
	names.sort_unstable();
	names.dedup();
	assert_eq!(names.len(), NodeKind::ALL.len());
}
