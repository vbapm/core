//! Checks what each part of a declaration file means for the code that uses the library. The format is
//! in `docs/design/library-declarations.md`.

use std::num::NonZeroUsize;

use vba_check::{File, Library, ModuleKind, Surroundings, check_project};

/// The start of a library whose names are all known.
const HEAD: &str = "Attribute VB_Name = \"L\"\nAttribute Lib_Closed = True\n";

/// The mistakes of some lines in a procedure, or of a whole module if there is a `Sub`.
#[track_caller]
fn check_with(declarations: &[Option<&str>], lines: &str) -> Vec<String> {
	let libraries: Vec<_> = declarations
		.iter()
		.map(|code| code.map(|code| Library::new(code).unwrap()))
		.collect();
	let libraries: Vec<_> = libraries.iter().map(Option::as_ref).collect();
	let is_module = lines.contains("Sub ");
	let code = match is_module {
		true => lines.to_owned(),
		false => format!("Option Explicit\nSub P()\nDim x, n As Long\n{lines}\nEnd Sub"),
	};
	let file = File {
		name: "T",
		code: &code,
		kind: match is_module {
			true => ModuleKind::Class,
			false => ModuleKind::Standard,
		},
	};
	let surroundings = Surroundings {
		libraries: &libraries,
		project_name: Some("VBAProject"),
		has_all_modules: true,
		..Surroundings::default()
	};
	let reports = check_project(&[file], &surroundings, NonZeroUsize::MIN);
	assert_eq!(reports[0].tree.as_ref().unwrap().errors(), &[], "{code}");
	let problems = reports[0].problems.iter();
	problems.map(|problem| problem.message(&code)).collect()
}

#[track_caller]
fn valid(declarations: &str, lines: &str) {
	let problems = check_with(&[Some(declarations)], lines);
	assert!(problems.is_empty(), "{problems:?} in {lines}");
}

#[track_caller]
fn wrong(declarations: &str, lines: &str) {
	let problems = check_with(&[Some(declarations)], lines);
	assert_eq!(problems.len(), 1, "{problems:?} in {lines}");
}

fn closed(text: &str) -> String {
	format!("{HEAD}{text}")
}

#[test]
fn incomplete_files_give_no_false_mistakes() {
	// The library is not closed
	valid("Class A\nEnd Class", "x = Unknown\nDim b As Missing");
	// The class is not closed
	valid(&closed("Class A\nEnd Class"), "Dim a As A\nx = a.Unknown");
	// Without types
	let library = closed("Class A\nFunction B(C)\nPublic D\nEnd Class");
	valid(&library, "Dim a As A\nn = a.B(a)\na.D = a\nSet x = a.D");
	// Without `ByVal` or `ByRef`
	let library = closed("Class A\nEvent B(C As Long)\nEnd Class");
	let code = "Dim WithEvents a As A\nPrivate Sub a_B(ByVal C As Long)\nEnd Sub";
	valid(&library, code);
	valid(&library, &code.replace("ByVal", "ByRef"));
	wrong(&library, &code.replace("Long", "String"));
	// Without a type
	let library = closed("Class A\nEvent B(ByVal C)\nEnd Class");
	valid(&library, code);
	wrong(&library, &code.replace("ByVal", "ByRef"));
	// A type that does not exist
	let library = closed("Class A\nFunction B() As Other.Missing\nEnd Class");
	valid(&library, "Dim a As A\nn = a.B\nx = a.B.C.D");
}

#[test]
fn closed_libraries_and_classes() {
	let library = closed("Class A\nAttribute Lib_Closed = True\nSub B()\nEnd Class");
	wrong(&library, "x = Unknown");
	wrong(&library, "Dim b As Missing");
	wrong(&library, "Dim a As A\na.Unknown");
	valid(&library, "Dim a As A\na.B\nDim b As L.A\nb.B");
}

#[test]
fn attributes() {
	let class = "Class A\nAttribute Lib_Closed = True\n";
	wrong(&closed(&format!("{class}End Class")), "Set x = New A");
	let library = format!("{class}Attribute VB_Creatable = True\nEnd Class");
	valid(&closed(&library), "Set x = New A");
	// The name of the class is an object
	let library = format!("{class}Attribute VB_PredeclaredId = True\nSub B()\nEnd Class");
	valid(&closed(&library), "A.B");
	wrong(&closed(&library), "A.C");
	// Its members need no object
	let library = format!("{class}Attribute VB_GlobalNameSpace = True\nSub B()\nEnd Class");
	valid(&closed(&library), "B");
	wrong(&closed(&library), "B 1");
	// A default member
	let library = format!("{class}Property Get B() As Long\nEnd Class");
	let library = library.replace("End Class", "Attribute B.VB_UserMemId = 0\nEnd Class");
	valid(&closed(&library), "Dim a As A\nn = a");
	// A member that is hidden is checked, and one that code should not use is not
	let library = format!("{class}Sub B()\nAttribute B.VB_MemberFlags = \"40\"\nEnd Class");
	wrong(&closed(&library), "Dim a As A\na.B 1");
	for flags in ["\"1\"", "\"41\""] {
		let library = library.replace("\"40\"", flags);
		valid(&closed(&library), "Dim a As A\na.B 1");
	}
}

#[test]
fn aliases() {
	let library = closed(
		"Alias A As B\nAlias B As C\nClass C\nAttribute Lib_Closed = True\n\
		 Attribute VB_Creatable = True\nSub D()\nEnd Class\nAlias E As F\nEnum F\nG = 1\nEnd Enum\n\
		 Alias H As I\nAlias I As H\nAlias J As Any",
	);
	valid(
		&library,
		"Dim a As A\na.D\nDim c As C\nSet a = c\nDim e As E\ne = G",
	);
	wrong(&library, "Dim a As A\na.Unknown");
	valid(&library, "Set x = New C");
	wrong(&library, "Set x = New A");
	// Two that refer to each other, and one that can be anything
	valid(&library, "Dim h As H\nh.Unknown\nDim j As J\nj.Unknown");
}

#[test]
fn members_of_modules() {
	let library = closed(
		"Module A\nFunction Left$(B)\nFunction Mid$(B)\nFunction Mid(B, C) As Long\nConst D = 1\n\
		 Public E As Long\nPublic ReadOnly F As Long\n#If Win64 Then\nSub G()\n#Else\nSub H()\n\
		 #End If\nEnd Module",
	);
	valid(&library, "x = D + E + F\nE = 1\nG\nA.G\nL.A.G\nL.G");
	wrong(&library, "D = 1");
	wrong(&library, "F = 1");
	wrong(&library, "H");
	wrong(&library, "A.Unknown");
}

/// The types of a library can come from another one, in any order.
#[test]
fn types_of_other_libraries() {
	let one = "Attribute VB_Name = \"One\"\nAttribute Lib_Closed = True\n\
		 Module A\nFunction B() As Two.C\nEnd Module";
	let two = "Attribute VB_Name = \"Two\"\nAttribute Lib_Closed = True\n\
		 Class C\nAttribute Lib_Closed = True\nSub D()\nEnd Class";
	for libraries in [[Some(one), Some(two)], [Some(two), Some(one)]] {
		assert_eq!(check_with(&libraries, "B.D").len(), 0);
		assert_eq!(check_with(&libraries, "B.E").len(), 1);
	}
	assert_eq!(check_with(&[Some(one), None], "B.E").len(), 0);
	assert_eq!(check_with(&[Some(one)], "B.E").len(), 0);
}

#[test]
fn files_with_mistakes_are_refused() {
	let errors = Library::new("Class A\nSub B(\nEnd Class").unwrap_err();
	assert_eq!((errors.len(), errors[0].start), (1, 14));
	assert_eq!(Library::new(HEAD).unwrap().name(), "L");
}
