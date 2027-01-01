import { stripVTControlCharacters } from "util";
import { reset } from "../../../tests/__helpers__/project";
import { standard } from "../../../tests/__fixtures__";
import { env } from "../../env";
import { Target } from "../../manifest/target";
import { Project } from "../../project";
import { join } from "../../utils/path";
import { checkProject } from "../../vba/check-project";
import { BuildGraph } from "../build-graph";
import { Component, ComponentType } from "../component";
import { Codepage } from "../encoding-sniffer";
import { CheckOptions, reportCodeProblems } from "../report-code-problems";

const project = { paths: { dir: "/project" } } as Project;
/** It has ThisWorkbook, Sheet1, Sheet2 and Sheet3. */
const workbook = { path: join(standard, "targets/xlsm") } as Target;

const component = (type: ComponentType, name: string, ...lines: string[]) =>
	new Component(type, [`Attribute VB_Name = "${name}"`, ...lines].join("\r\n"), Codepage.Unknown, {
		path: `/project/src/${name}.bas`
	});
const module = (name: string, ...lines: string[]) => component("module", name, ...lines);
const graphOf = (...components: Component[]): BuildGraph => ({
	name: "VBAProject",
	components,
	references: [],
	fromDependencies: { components: new Map(), references: new Map() }
});
const report = (graph: BuildGraph, target?: Target, options: CheckOptions = {}) =>
	reportCodeProblems(project, graph, target, { isMac: false, ...options });

let log: jest.SpyInstance;
beforeEach(() => {
	log = jest.spyOn(env.reporter, "log").mockImplementation(() => {});
});
afterEach(() => {
	jest.restoreAllMocks();
	reset();
});
/** Logged messages, without their colors. */
const logged = () => log.mock.calls.map(([id, message]) => [id, stripVTControlCharacters(message)]);

const MISSING = ["Option Explicit", "Sub A()", "Missing = 1", "End Sub"];

test("logs nothing for valid code", async () => {
	const code = ["Sub B()", "Sheet1.Range(ThisWorkbook.Name).Value = 1", "End Sub"];
	await report(graphOf(module("A", "Option Explicit", ...code)), workbook);
	await report(graphOf(module("A", "Option Explicit", ...code)));
	expect(logged()).toEqual([]);
});

test("lists the problems of the project and of its dependencies", async () => {
	const own = module("Own", "Sub A()", "x = (1", "End Sub");
	const other = module("Other", ...MISSING);
	const graph = graphOf(own, other);
	graph.fromDependencies.components.set(other, "package");

	await report(graph, workbook);
	expect(logged()).toEqual([
		[
			"code-problems",
			"WARN: VBA cannot compile the code of these source files:\n\n" +
				"  src/Own.bas:3:7: Expected `)`\n" +
				'  src/Other.bas:4:1 (from "package"): `Missing` is not declared\n'
		]
	]);
});

test("limits the number of listed problems", async () => {
	const lines = Array<string>(25).fill("x =");
	await report(graphOf(module("A", "Sub B()", ...lines, "End Sub")));
	expect(logged()[0][1]).toMatch(/src\/A\.bas:22:4: Expected an expression\n {2}and 5 more\n$/);
});

test("reports no missing name if something is not known", async () => {
	// A new workbook has sheets whose name depends on the language of Office
	await report(graphOf(module("A", ...MISSING)));
	const graph = graphOf(module("A", ...MISSING));
	const reference = { guid: "{420B2830-E718-11CF-893D-00A0C9054228}", major: 1, minor: 0 };
	graph.references.push({ name: "Scripting", ...reference });
	await report(graph, workbook);
	await report(graphOf(module("A", ...MISSING)), workbook, { isMac: true });
	expect(logged()).toEqual([]);
});

test("uses the library of forms only with a form or its reference", async () => {
	const code = module("A", "Sub B()", "Dim x As MSForms.TextBox", "End Sub");
	await report(graphOf(code, component("form", "UserForm1")), workbook);
	const graph = graphOf(code);
	const reference = { guid: "{0D452EE1-E08F-101A-852E-02608C4D0BB4}", major: 2, minor: 0 };
	graph.references.push({ name: "MSForms", ...reference });
	await report(graph, workbook);
	expect(logged()).toEqual([]);

	await report(graphOf(code), workbook);
	expect(logged()).toHaveLength(1);
});

test("knows which classes are documents", async () => {
	const code = ["Sub B()", "Me.Calculate", "End Sub"];
	await report(graphOf(component("class", "sheet1", ...code)), workbook);
	expect(logged()).toEqual([]);
	await report(graphOf(component("class", "Class1", ...code)), workbook);
	expect(logged()).toHaveLength(1);
});

test("checks each file alone when the project cannot be checked", async () => {
	const check: typeof checkProject = project => {
		if (project.files.some(({ code }) => code.includes("Broken"))) {
			throw new WebAssembly.RuntimeError("unreachable");
		}
		return checkProject(project);
	};
	const graph = graphOf(module("Broken"), module("A", "Sub B()", "x =", "End Sub"));
	await report(graph, workbook, { check });
	expect(logged().map(([id]) => id)).toEqual(["code-problems", "code-unchecked"]);
	expect(logged()[1][1]).toContain("\n\n  src/Broken.bas\n");
});
