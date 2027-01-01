import { readFileSync } from "node:fs";
import { checkProject, ModuleKind, ProjectToCheck } from "../check-project";

const library = (name: string) =>
	readFileSync(new URL(`../libraries/${name}.d.vba`, import.meta.url), "utf8");
const excel = ["VBA", "Excel", "stdole", "Office"].map(library);

const check = (code: string, project: Partial<ProjectToCheck> = {}) =>
	checkProject({
		files: [{ name: "Module1", kind: ModuleKind.Standard, code }],
		libraries: excel,
		projectName: "VBAProject",
		hasAllModules: true,
		...project
	});
const procedure = (...lines: string[]) => ["Sub A()", ...lines, "End Sub"].join("\r\n");

test("finds nothing in valid code", () => {
	const code = procedure('Range("A1").Value = Left$("é 😊", 1)', "VBAProject.Module1.A");
	expect(check(code)).toEqual({ files: [[]], libraries: [[], [], [], []] });
	expect(check("", { files: [], libraries: [] })).toEqual({ files: [], libraries: [] });
});

test("finds syntax errors and other compile errors in their order", () => {
	const { files } = check(
		[procedure('s = "é 😊": Nothere 1'), "Sub B()", "x = (1", "End Sub"].join("\r\n")
	);
	expect(files).toMatchObject([
		[
			{ kind: "undeclared-procedure", line: 2, column: 13 },
			{ kind: "expected", message: "Expected `)`", line: 5, column: 7 }
		]
	]);
});

test("uses the other files of the project", () => {
	const { files } = check("", {
		files: [
			{
				name: "Module1",
				kind: ModuleKind.Standard,
				code: procedure("Dim c As New Class1", "c.B 1")
			},
			{ name: "Class1", kind: ModuleKind.Class, code: "Sub B()\r\nEnd Sub" }
		]
	});
	expect(files).toMatchObject([[{ line: 3 }], []]);
});

test("reports no missing name when a library is not known", () => {
	expect(check(procedure("Nothere 1"), { libraries: [...excel, undefined] }).files).toEqual([[]]);
});

test("gives the mistakes of a declaration file, which is not used", () => {
	const { files, libraries } = check(procedure("Nothere 1"), { libraries: [...excel, "Class"] });
	expect(files).toEqual([[]]);
	expect(libraries.slice(0, 4)).toEqual([[], [], [], []]);
	expect(libraries[4]).toMatchObject([
		{ line: 1, column: 1 },
		{ line: 1, column: 6 }
	]);
});
