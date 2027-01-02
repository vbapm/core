//! Checks the statements, the blocks and the expressions that the parser finds.

use vba_syntax::{BlockId, Constants, NodeId, NodeKind, SyntaxTree, parse, parse_with};

/// Writes a node and its children: `addition(a, integer-literal 1)`.
fn show(tree: &SyntaxTree, code: &str, id: NodeId) -> String {
	let kind = tree.node(id).kind;
	let children: Vec<_> = tree
		.children(id)
		.map(|child| show(tree, code, child))
		.collect();
	match kind {
		NodeKind::Name | NodeKind::NameExpression => tree.text(id, code).to_owned(),
		_ if children.is_empty() => format!("{} `{}`", kind.name(), tree.text(id, code)),
		_ => format!("{}({})", kind.name(), children.join(", ")),
	}
}

/// The first statement in a procedure.
#[track_caller]
fn statement(code: &str) -> String {
	let code = format!("Sub Test()\n{code}\nEnd Sub");
	let tree = parse(&code).unwrap();
	assert_eq!(tree.errors(), &[]);
	show(&tree, &code, tree.statements()[1].node)
}

#[track_caller]
fn expression(code: &str) -> String {
	let text = statement(&format!("x = {code}"));
	let inner = text.strip_prefix("let-statement(x, ").unwrap();
	inner.strip_suffix(')').unwrap().to_owned()
}

/// The messages and the text of the mistakes.
fn errors(code: &str) -> Vec<(String, &str)> {
	let tree = parse(code).unwrap();
	let text = |start, end| &code[start as usize..end as usize];
	tree.errors()
		.iter()
		.map(|error| (error.kind.to_string(), text(error.start, error.end)))
		.collect()
}

fn procedures(code: &str) -> Vec<&str> {
	let tree = parse(code).unwrap();
	let names = tree.procedures(code).map(|(_, name)| name);
	names.collect()
}

#[test]
fn order_of_operators() {
	assert_eq!(expression("a + b * c"), "addition(a, multiplication(b, c))");
	assert_eq!(expression("a - b - c"), "subtraction(subtraction(a, b), c)");
	assert_eq!(expression("-a ^ b"), "negation(exponentiation(a, b))");
	assert_eq!(expression("a ^ -b * c"), {
		"multiplication(exponentiation(a, negation(b)), c)"
	});
	assert_eq!(expression("a \\ b * c Mod d"), {
		"modulo(integer-division(a, multiplication(b, c)), d)"
	});
	assert_eq!(expression("a & b + c"), "concatenation(a, addition(b, c))");
	assert_eq!(expression("Not a = b And c"), "and(not(equal(a, b)), c)");
	assert_eq!(expression("a = Not b = c"), "equal(a, not(equal(b, c)))");
	assert_eq!(expression("a Or b And c Imp d"), "imp(or(a, and(b, c)), d)");
	assert_eq!(
		expression("a Is Nothing"),
		"is(a, nothing-literal `Nothing`)"
	);
	// `^` is the symbol of a type with 64 bits
	assert_eq!(expression("a^2"), "exponentiation(a, integer-literal `2`)");
}

#[test]
fn references() {
	assert_eq!(expression("a.b(1).c"), {
		"member-access(index-expression(member-access(a, b), argument-list(integer-literal `1`)), c)"
	});
	assert_eq!(expression("a!b"), "dictionary-access(a, b)");
	assert_eq!(expression(".Name"), "with-member-access(Name)");
	assert_eq!(expression("Left$(a, 1)"), {
		"index-expression(Left$, argument-list(a, integer-literal `1`))"
	});
	assert_eq!(expression("f(, b:=1)"), {
		"index-expression(f, argument-list(omitted-argument ``, named-argument(b, integer-literal `1`)))"
	});
	assert_eq!(expression("TypeOf a.b Is Excel.Range"), {
		"type-of-expression(member-access(a, b), type-name(Excel, Range))"
	});
	assert_eq!(expression("New Collection"), {
		"new-expression(type-name(Collection))"
	});
}

/// The editor decides from the space and from what follows the parentheses.
#[test]
fn calls_and_assignments() {
	assert_eq!(statement("a"), "call-statement(a)");
	assert_eq!(statement("a .b"), {
		"call-statement(a, argument-list(with-member-access(b)))"
	});
	assert_eq!(statement("a.b"), "call-statement(member-access(a, b))");
	assert_eq!(statement("a (1), 2"), {
		"call-statement(a, argument-list(parenthesized-expression(integer-literal `1`), integer-literal `2`))"
	});
	assert_eq!(statement("a (1) = 2"), {
		"let-statement(index-expression(a, argument-list(integer-literal `1`)), integer-literal `2`)"
	});
	assert_eq!(statement("a (1).b c"), {
		"call-statement(member-access(index-expression(a, argument-list(integer-literal `1`)), b), argument-list(c))"
	});
	assert_eq!(statement("a -1"), {
		"call-statement(a, argument-list(negation(integer-literal `1`)))"
	});
	assert_eq!(statement("Debug.Print a; Tab(2), b"), {
		"call-statement(member-access(Debug, Print), output-list(a, output-position(integer-literal `2`), b))"
	});
	assert_eq!(statement("Mid(a, 1) = b"), {
		"mid-statement(index-expression(Mid, argument-list(a, integer-literal `1`)), b)"
	});
}

#[test]
fn declarations() {
	assert_eq!(statement("Dim a(1 To 2) As String * 5, b As New C.D"), {
		"variable-declaration(\
		 variable(a, array-bounds(range(integer-literal `1`, integer-literal `2`)), \
		 as-clause(type-name `String`, integer-literal `5`)), \
		 variable(b, as-clause(type-name(C, D))))"
	});
	let code = "Function F(Optional ByVal a As Long = 1, b()) As Long\nEnd Function";
	let tree = parse(&code.replace("b()", "Optional b")).unwrap();
	assert_eq!(tree.errors(), &[]);
	let header = tree.statements()[0].node;
	assert_eq!(
		show(&tree, &code.replace("b()", "Optional b"), header),
		"function-declaration(F, parameter-list(\
		 parameter(a, as-clause(type-name `Long`), integer-literal `1`), parameter(b)), \
		 as-clause(type-name `Long`))"
	);
	assert_eq!(
		errors(code),
		[(
			"Expected `Optional`, like the parameter before".to_owned(),
			"b"
		)]
	);
}

/// Each block with the first and the last line.
fn blocks<'a>(tree: &SyntaxTree, code: &'a str) -> Vec<(&'static str, usize, &'a str, &'a str)> {
	let depth = |mut id: BlockId| {
		let mut depth = 0;
		while let Some(parent) = tree.block(id).parent {
			depth += 1;
			id = parent;
		}
		depth
	};
	let ids = tree
		.statements()
		.iter()
		.filter_map(|statement| statement.block);
	let last = ids.max();
	(0..tree.blocks().len())
		.map(|index| {
			let block = tree.blocks()[index];
			let text = |id| tree.text(tree.statement(id).node, code);
			let id = tree
				.statements()
				.iter()
				.filter_map(|statement| statement.block)
				.find(|id| id.index() == index);
			let depth = id.or(last).map_or(0, depth);
			(
				block.kind.name(),
				depth,
				text(block.start),
				block.end.map_or("", text),
			)
		})
		.collect()
}

#[test]
fn nested_blocks() {
	let code = "Sub A()\nFor i = 1 To 2: For j = 1 To 2\nIf a Then b\nNext j, i\nEnd Sub";
	let tree = parse(code).unwrap();
	assert_eq!(tree.errors(), &[]);
	assert_eq!(
		blocks(&tree, code),
		[
			("sub", 0, "Sub A()", "End Sub"),
			("for", 1, "For i = 1 To 2", "Next j, i"),
			("for", 2, "For j = 1 To 2", "Next j, i"),
			("single-line-if", 3, "If a Then", ""),
		]
	);
}

#[test]
fn branches_that_share_a_body() {
	let code = "#If Mac Then\nSub A(x)\n#Else\nSub A(y)\n#End If\nx = 1\nEnd Sub\nSub B()\nEnd Sub";
	let tree = parse(code).unwrap();
	assert_eq!(tree.errors(), &[]);
	assert_eq!(procedures(code), ["A", "A", "B"]);
	let [mac, other, _] = tree.blocks() else {
		panic!("{:?}", tree.blocks());
	};
	assert_eq!(mac.same_as.map(BlockId::index), Some(1));
	assert_eq!((mac.end, other.same_as), (None, None));
	assert!(other.end.is_some());
	let body = tree
		.statements()
		.iter()
		.find(|statement| tree.node(statement.node).kind == NodeKind::LetStatement);
	assert_eq!(body.unwrap().block.map(BlockId::index), Some(1));
	let active: Vec<_> = tree
		.branches()
		.iter()
		.map(|branch| branch.is_active)
		.collect();
	assert_eq!(active, [false, true]);
}

/// The other branch would need its own `End If`.
#[test]
fn branches_with_different_blocks() {
	let code = |condition| {
		format!(
			"Sub A()\n#If {condition} Then\nIf a Then\n#End If\nb = 1\nEnd Sub\nSub B()\nEnd Sub"
		)
	};
	assert_eq!(errors(&code("False")), []);
	let wrong = code("True");
	assert_eq!(
		errors(&wrong),
		[("`If` without `End If`".to_owned(), "If a Then")]
	);
	assert_eq!(procedures(&wrong), ["A", "B"]);
}

/// Measured in Excel: see `Constants`.
#[test]
fn conditions() {
	let is_active = |condition: &str| {
		let code = format!("#Const Debugging = 1\n#If {condition} Then\n(\n#End If\n");
		!errors(&code).is_empty()
	};
	for condition in [
		"VBA7",
		"VBA7 = 1",
		"Not VBA7",
		"Win32 And Win64",
		"Not Mac",
		"DEBUGGING",
		"Other = 0",
		"\"a\" = \"A\"",
		"True + True = -2",
		"CInt(\"1\") = 1",
		"Len(\"ab\") = 2",
		"Len(\"\"\"\") = 1",
		"Len(\"\"\"a\"\"\") = 3",
		"&HFFFF = -1",
		"900719925474.0987@ < 900719925474.0988@",
		"1.5@ = 1.5 And 2@ > 1",
	] {
		assert!(is_active(condition), "{condition}");
	}
	for condition in [
		"VBA7 = -1",
		"Win64 = True",
		"Win16",
		"Mac",
		"Other",
		"Other = 1",
	] {
		assert!(!is_active(condition), "{condition}");
	}
}

#[test]
fn constants_can_be_given() {
	let code = "#If Mac Then\n(\n#End If";
	let mut constants = Constants::default();
	assert_eq!(parse(code).unwrap().errors().len(), 0);
	constants.set("mac", 1.0);
	assert_eq!(parse_with(code, &constants).unwrap().errors().len(), 1);
	let code = "Sub A()\n#If Mac And MAC_OFFICE_VERSION >= 15 And Win64 Then\nx = (\n#Else\n\
		x = (\nx = (\n#End If\nEnd Sub";
	assert_eq!(parse(code).unwrap().errors().len(), 2);
	let on_mac = parse_with(code, &Constants::mac()).unwrap();
	assert_eq!(on_mac.errors().len(), 1);
}

/// A name has its value after its line, even if that line is in a branch that is not active.
#[test]
fn constants_of_the_module() {
	assert_eq!(errors("#If A Then\n(\n#End If\n#Const A = 1").len(), 0);
	assert_eq!(
		errors("#If False Then\n#Const A = 1\n#End If\n#If A Then\n(\n#End If").len(),
		1
	);
}

#[test]
fn mistakes_do_not_reach_the_next_statement() {
	let code = "Sub A()\nx = 1 + * 2: y = (1\nFor i = 1 To\nz = 1\nNext\nEnd Sub\nSub B()\nEnd Sub";
	let expected = [
		("Expected an expression", "*"),
		("Expected `)`", ""),
		("Expected an expression", ""),
	];
	let expected: Vec<_> = expected.iter().map(|&(a, b)| (a.to_owned(), b)).collect();
	assert_eq!(errors(code), expected);
	assert_eq!(procedures(code), ["A", "B"]);
}

#[test]
fn space_before_ampersand() {
	assert_eq!(
		errors("Sub A()\nx = a&b\nEnd Sub"),
		[(
			"Add a space before `&`, otherwise it gives the type of the name".to_owned(),
			"&"
		)]
	);
}

#[test]
fn module_header() {
	let code = "VERSION 5.00\r\nObject = \"{F9043C88}#2.0#0\"; \"MSCOMCTL.OCX\"\r\nBegin {C62A} F \r\n   Begin X Y\r\n      A = \"F.frx\":0000\r\n   End\r\nEnd\r\nAttribute VB_Name = \"F\"\r\nSub A()\r\nEnd Sub\r\n";
	let tree = parse(code).unwrap();
	assert_eq!(tree.errors(), &[]);
	let kinds: Vec<_> = tree
		.statements()
		.iter()
		.map(|statement| tree.node(statement.node).kind.name())
		.collect();
	assert_eq!(
		kinds,
		[
			"module-header",
			"attribute",
			"sub-declaration",
			"end-clause"
		]
	);
	assert!(
		tree.text(tree.statements()[0].node, code)
			.ends_with("\r\nEnd")
	);
}

#[test]
fn first_line_is_checked() {
	let message = "This is only allowed in a procedure".to_owned();
	assert_eq!(errors("Else"), [(message, "Else")]);
}
