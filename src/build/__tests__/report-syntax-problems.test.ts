import { stripVTControlCharacters } from "util";
import { reset } from "../../../tests/__helpers__/project";
import { env } from "../../env";
import { Project } from "../../project";
import { checkSyntax } from "../../vba/syntax";
import { BuildGraph } from "../build-graph";
import { Component } from "../component";
import { Codepage } from "../encoding-sniffer";
import { reportSyntaxProblems } from "../report-syntax-problems";

const project = { paths: { dir: "/project" } } as Project;
const module = (name: string, ...lines: string[]) =>
	new Component(
		"module",
		[`Attribute VB_Name = "${name}"`, ...lines].join("\r\n"),
		Codepage.Unknown,
		{ path: `/project/src/${name}.bas` }
	);
const graphOf = (...components: Component[]): BuildGraph => ({
	name: "VBAProject",
	components,
	references: [],
	fromDependencies: { components: new Map(), references: new Map() }
});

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

test("logs nothing for valid code", () => {
	reportSyntaxProblems(project, graphOf(module("A", "Sub B()", "End Sub")));
	expect(logged()).toEqual([]);
});

test("lists the problems of the project and of its dependencies", () => {
	const own = module("Own", "Sub A()", "x = (1", "End Sub");
	const other = module("Other", "Sub A()", "x = ", "End Sub");
	const graph = graphOf(own, other);
	graph.fromDependencies.components.set(other, "package");

	reportSyntaxProblems(project, graph);
	expect(logged()).toEqual([
		[
			"syntax-problems",
			"WARN: These source files contain syntax errors:\n\n" +
				"  src/Own.bas:3:7: Expected `)`\n" +
				'  src/Other.bas:3:4 (from "package"): Expected an expression\n'
		]
	]);
});

test("limits the number of listed problems", () => {
	const lines = Array<string>(25).fill("x =");
	reportSyntaxProblems(project, graphOf(module("A", "Sub B()", ...lines, "End Sub")));
	expect(logged()[0][1]).toMatch(/src\/A\.bas:22:4: Expected an expression\n {2}and 5 more\n$/);
});

test("continues when a file cannot be checked", () => {
	const check: typeof checkSyntax = code => {
		if (code.includes("Broken")) throw new WebAssembly.RuntimeError("unreachable");
		return checkSyntax(code);
	};
	const graph = graphOf(module("Broken"), module("A", "Sub B()", "x =", "End Sub"));
	reportSyntaxProblems(project, graph, check);
	expect(logged().map(([id]) => id)).toEqual(["syntax-problems", "syntax-unchecked"]);
	expect(logged()[1][1]).toContain("\n\n  src/Broken.bas\n");
});
