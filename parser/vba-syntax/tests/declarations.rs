//! Checks declaration files (`.d.vba`), which describe a library. The format is in
//! `docs/design/library-declarations.md`.

use vba_syntax::{BlockKind, Constants, NodeId, NodeKind, SyntaxTree, parse, parse_declarations};

fn read(code: &str) -> SyntaxTree {
	parse_declarations(code, &Constants::default()).unwrap()
}

/// The messages and the text of the mistakes.
fn errors(code: &str) -> Vec<(String, &str)> {
	let tree = read(code);
	tree.errors()
		.iter()
		.map(|error| {
			let text = &code[error.start as usize..error.end as usize];
			(error.kind.to_string(), text)
		})
		.collect()
}

#[track_caller]
fn valid(code: &str) -> SyntaxTree {
	assert_eq!(errors(code), &[], "{code}");
	read(code)
}

/// The only mistake of the code.
#[track_caller]
fn error(code: &str) -> (String, &str) {
	let mut errors = errors(code);
	assert_eq!(errors.len(), 1, "{errors:?} in {code}");
	errors.remove(0)
}

#[track_caller]
fn assert_error(code: &str, message: &str, text: &str) {
	assert_eq!(error(code), (message.to_owned(), text), "{code}");
}

/// Writes a node and its children: `constant(a, as-clause(type-name `Long`))`.
fn show(tree: &SyntaxTree, code: &str, id: NodeId) -> String {
	let kind = tree.node(id).kind;
	let children: Vec<_> = tree
		.children(id)
		.map(|child| show(tree, code, child))
		.collect();
	match kind {
		NodeKind::Name => tree.text(id, code).to_owned(),
		_ if children.is_empty() => format!("{} `{}`", kind.name(), tree.text(id, code)),
		_ => format!("{}({})", kind.name(), children.join(", ")),
	}
}

/// A line of a class.
#[track_caller]
fn member(line: &str) -> String {
	let code = format!("Class A\n{line}\nEnd Class");
	let tree = valid(&code);
	assert_eq!(tree.statements().len(), 3);
	show(&tree, &code, tree.statements()[1].node)
}

const EXAMPLE: &str = r#"' The comments are allowed
Attribute VB_Name = "Scripting"
Attribute Lib_Guid = "{420B2830-E718-11CF-893D-00A0C9054228}"
Attribute Lib_Version = "1.0"

Enum IOMode
    ForReading = 1
    ForWriting = 2
End Enum

Type Point
    X As Long
    Name As Any
End Type

Alias OLE_COLOR As Long
Alias [_Folders] As Folders

Module Strings
    Const vbTab As String = "	"
    Const vbCrLf As String
    Function Len(Expression) As Variant
    Property Get Timer() As Single
End Module

Class Folders
    Attribute Lib_Closed = True
    Implements IFolders
    Event Change(ByVal Target As Folder, Cancel As Boolean)
    Function Add(ByVal Name As String) As Folder
    Property Get Item(ByVal Key As Variant) As Folder
    Attribute Item.VB_UserMemId = 0
    Property Get [_NewEnum]() As IUnknown
    Property Let Name(ByVal RHS As String)
    Property Set Parent(ByVal RHS As Object)
    Public Title As String
    Public ReadOnly Count As Long
End Class

Class Empty
End Class
"#;

#[test]
fn every_part_of_the_format() {
	let tree = valid(EXAMPLE);
	let blocks: Vec<_> = tree.blocks().iter().map(|block| block.kind).collect();
	assert_eq!(
		blocks,
		[
			BlockKind::Enum,
			BlockKind::Type,
			BlockKind::Module,
			BlockKind::Class,
			BlockKind::Class
		]
	);
	assert!(tree.blocks().iter().all(|block| block.end.is_some()));
	assert_eq!(tree.procedures(EXAMPLE).count(), 0);
	assert_eq!(tree.comments().len(), 1);
}

#[test]
fn members_know_their_class() {
	let code = "Class A\nSub B()\nEnd Class\nAlias C As A";
	let tree = valid(code);
	let blocks: Vec<_> = tree
		.statements()
		.iter()
		.map(|statement| statement.block.map(|id| tree.block(id).kind))
		.collect();
	let class = Some(BlockKind::Class);
	// Like `Type`, the first line is not in its own block
	assert_eq!(blocks, [None, class, class, None]);
}

#[test]
fn parts_of_the_declarations() {
	assert_eq!(
		member("Public ReadOnly A As Long"),
		"read-only-declaration(variable(A, as-clause(type-name `Long`)))"
	);
	assert_eq!(
		member("Public A() As Excel.Range"),
		"variable-declaration(variable(A, array-bounds `()`, as-clause(type-name(Excel, Range))))"
	);
	assert_eq!(
		member("Public Function A() As Long()"),
		"function-declaration(A, parameter-list `()`, as-clause(type-name `Long`))"
	);
	let code = "Alias A As Any\nClass B\nEnd Class\nModule C\nEnd Module";
	let tree = valid(code);
	let show = |index: usize| show(&tree, code, tree.statements()[index].node);
	assert_eq!(show(0), "alias-declaration(A, as-clause(type-name `Any`))");
	assert_eq!(show(1), "class-declaration(B)");
	assert_eq!(show(3), "module-declaration(C)");
}

#[test]
fn keywords_are_names() {
	for line in [
		"Function Select(ByVal To As Variant, Type, Optional ByVal From As Any) As Object",
		"Sub Close()",
		"Sub End()",
		"Sub Else(Else)",
		"Property Get Type() As Long",
		"Property Get Property() As Long",
		"Property Get Get() As Long",
		"Event Open()",
		"Public Type As Long",
		"Public Function As Long",
		"Public ReadOnly As Long",
		"Public ReadOnly Next As Long",
		"Function Left$(String)",
		"Property Let Date$(ByVal RHS As String)",
		"Attribute Select.VB_MemberFlags = \"40\"",
		"Function Save([Optional], [As] As Long)",
	] {
		member(line);
	}
	valid("Class Class\nEnd Class\nModule Module\nEnd Module\nAlias Alias As Long");
	valid("Enum Enum\nClass = 1\nEnd\nFunction\nPublic = 3\nEnd Enum");
	valid("Type Type\nClass As Long\nEnd As Long\nPublic As Any\nFunction As Long\nEnd Type");
}

#[test]
fn missing_information_is_accepted() {
	for line in [
		"Function A",
		"Function A()",
		"Function A(B)",
		"Function A(Optional B)",
		"Function A(ParamArray B())",
		"Public A",
		"Public ReadOnly A",
		"Event A",
		"Event A(Optional B)",
	] {
		member(line);
	}
	valid("Module A\nConst B\nConst C As Long, D = 1\nEnd Module");
	valid("");
}

#[test]
fn conditional_compilation() {
	valid("Class A\n#If Win64 Then\nSub B()\n#Else\nSub B(C)\n#End If\nEnd Class");
	valid("#If Mac Then\nClass A\nx = 1\n#Else\nClass B\n#End If\nEnd Class");
}

#[test]
fn procedures_have_no_body() {
	let message = "A procedure has no body and no `End` in a declaration file";
	for (line, end) in [
		("Sub A()", "Sub"),
		("Function A()", "Function"),
		("Property Get A()", "Property"),
	] {
		let code = format!("Class B\n{line}\nEnd {end}\nEnd Class");
		assert_error(&code, message, end);
	}
	// Only the first line is reported
	assert_error(
		"Class A\nSub B()\nx = 1\ny = 2\nEnd Sub\nSub C()\nEnd Class",
		"Only declarations are allowed in this file",
		"x",
	);
}

#[test]
fn declarations_in_the_wrong_place() {
	let members = "This is only allowed in `Class` or `Module`";
	assert_error("Sub A()", members, "Sub");
	assert_error("Public A As Long", members, "Public");
	assert_error("Sub A()\nSub B()\nSub C()", members, "Sub");
	let class = "This is only allowed in `Class`";
	assert_error("Event A()", class, "Event");
	assert_error("Module A\nEvent B()\nEnd Module", class, "Event");
	assert_error("Module A\nImplements B\nEnd Module", class, "Implements");
	let module = "This is only allowed in `Module`";
	assert_error("Const A = 1", module, "Const");
	assert_error("Class A\nConst B = 1\nEnd Class", module, "Const");
	let file = "This is not allowed in `Class` or `Module`";
	assert_error("Class A\nAlias B As Long\nEnd Class", file, "Alias");
	assert_error(
		"Class A\nEnum B\nC\nEnd Enum\nSub D()\nEnd Class",
		file,
		"Enum",
	);
	assert_error(
		"Module A\nType B\nC As Long\nEnd Type\nEnd Module",
		file,
		"Type",
	);
}

#[test]
fn blocks_without_their_end() {
	assert_error("Class A", "`Class` without `End Class`", "Class A");
	assert_error(
		"Class A\nSub B()\nClass C\nEnd Class",
		"`Class` without `End Class`",
		"Class A",
	);
	assert_error(
		"Class A\nModule C\nEnd Module",
		"`Class` without `End Class`",
		"Class A",
	);
	assert_error(
		"Enum A\nB\nClass C\nEnd Class",
		"`Enum` without `End Enum`",
		"Enum A",
	);
	assert_error(
		"Class A\nEnd Module\nClass B\nEnd Class",
		"`Class` must end with `End Class`",
		"Module",
	);
	assert_error(
		"End Class",
		"`End Class` without the start of its block",
		"Class",
	);
	assert_error(
		"Enum A\nEnd Enum",
		"This block needs at least one member",
		"Enum",
	);
}

#[test]
fn other_mistakes() {
	let only = "Only declarations are allowed in this file";
	for (code, text) in [
		("Option Explicit", "Option"),
		("VERSION 1.0 CLASS", "VERSION"),
		("Declare Sub A Lib \"b\" ()", "Declare"),
		("DefInt A-Z", "DefInt"),
		("End", "End"),
		("End If", "End"),
		("1", "1"),
		("Else", "Else"),
	] {
		assert_error(code, only, text);
	}
	let public = "Expected a public declaration";
	assert_error("Private Enum A\nB\nEnd Enum", public, "Private");
	for (line, message, text) in [
		("Private A As Long", public, "Private"),
		("Friend Sub A()", public, "Friend"),
		("Dim A", public, "Dim"),
		("Public Public A", public, "Public"),
		("A As Long", "Expected `Public` before the name", "A"),
		(
			"ReadOnly A As Long",
			"Expected `Public` before the name",
			"ReadOnly",
		),
		("Property A()", "Expected `Get`, `Let` or `Set`", "A"),
		(
			"Sub A() As Long",
			"The statement should end before this",
			"As",
		),
		("Public A As New B", "Expected a type", "New"),
		("Public A(1) As Long", "Expected `)`", "1"),
		("Function A(As Long)", "Expected a name", "As"),
		("Property Let A", "Expected `(`", ""),
		(
			"Public Attribute A = 1",
			"The statement should end before this",
			"A",
		),
	] {
		assert_error(&format!("Class B\n{line}\nEnd Class"), message, text);
	}
	assert_error("Alias A", "Expected `As`", "");
	assert_error("Alias A = Long", "Expected `As`", "=");
	assert_error(
		"Class A.B\nEnd Class",
		"The statement should end before this",
		".",
	);
}

/// Normal code does not accept what only these files have.
#[test]
fn additions_are_refused_in_modules() {
	for code in [
		"Class A\nEnd Class",
		"Module A\nEnd Module",
		"Alias A As Long",
		"Public ReadOnly A As Long",
		"Function A() As Long",
		"Public A As Any",
		"Const A As Long",
		"Public Type As Long",
		"Sub Select()\nEnd Sub",
		"Sub A(To)\nEnd Sub",
		"Event A(Optional B)",
	] {
		assert!(!parse(code).unwrap().errors().is_empty(), "{code}");
	}
	// They are not reserved words
	for code in [
		"Dim Class, ReadOnly, Module, Alias",
		"Sub Class()\nEnd Sub",
		"Sub A()\nClass B\nReadOnly = 1\nEnd Sub",
	] {
		assert_eq!(parse(code).unwrap().errors(), &[], "{code}");
	}
}
