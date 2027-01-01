import { mkdtemp, rm, writeFile } from "fs/promises";
import { tmpdir } from "os";
import { Manifest } from "../../manifest";
import { Reference } from "../../manifest/reference";
import { join } from "../../utils/path";
import { BuildGraph } from "../build-graph";
import { selectLibraries } from "../select-libraries";

const SCRIPTING = "{420B2830-E718-11CF-893D-00A0C9054228}";
const MSFORMS = "{0D452EE1-E08F-101A-852E-02608C4D0BB4}";
const OFFICE = "{2DF8D04C-5BFA-101B-BDE5-00AA0044DE52}";
const reference = (name: string, guid: string, major = 1, minor = 0): Reference => {
	return { name, guid, major, minor };
};
const graphOf = (...references: Reference[]) =>
	({ components: [], references }) as any as BuildGraph;
const manifest = (name: string, declarations: Record<string, string> = {}) =>
	({
		name,
		declarations: Object.entries(declarations).map(([name, file]) => ({
			name,
			path: join(dir, file)
		}))
	}) as Manifest;

let dir: string;
beforeAll(async () => {
	dir = await mkdtemp(join(tmpdir(), "vbapm-declarations-"));
	const write = (file: string, guid?: string, version = "1.0") => {
		const attributes = guid
			? [`Attribute Lib_Guid = "${guid}"`, `Attribute Lib_Version = "${version}"`]
			: [];
		return writeFile(join(dir, file), ['Attribute VB_Name = "A"', ...attributes, ""].join("\n"));
	};
	await Promise.all([
		write("one.d.vba", SCRIPTING.toLowerCase()),
		write("two.d.vba", SCRIPTING, "1.2"),
		write("next.d.vba", SCRIPTING, "2.0"),
		write("office.d.vba", OFFICE, "2.8"),
		write("peer.d.vba")
	]);
});
afterAll(() => rm(dir, { recursive: true, force: true }));

/** The name of each library and the file that describes it. */
const select = async (graph: BuildGraph, project: Manifest, ...dependencies: Manifest[]) => {
	const { libraries } = await selectLibraries(graph, project, dependencies);
	return libraries.map(({ name, code, path }) => [name, path?.split("/").pop() ?? !!code]);
};
const DEFAULT = ["VBA", "Excel", "stdole", "Office"].map(name => [name, true]);

test("starts with the libraries that Excel adds", async () => {
	expect(await select(graphOf(), manifest("project"))).toEqual(DEFAULT);
	// They can be in the manifest too, and a project can replace their files
	const graph = graphOf(reference("Office", OFFICE, 2, 8), reference("MSForms", MSFORMS, 2, 0));
	expect(await select(graph, manifest("project"))).toEqual([...DEFAULT, ["MSForms", true]]);
	expect(await select(graphOf(), manifest("project", { Office: "office.d.vba" }))).toEqual([
		...DEFAULT.slice(0, 3),
		["Office", "office.d.vba"]
	]);
});

test("finds the files of the project, then of its dependencies", async () => {
	const graph = graphOf(reference("Scripting", SCRIPTING));
	const one = { Scripting: "one.d.vba" };
	const two = { Scripting: "two.d.vba" };
	const found = async (...manifests: [Manifest, ...Manifest[]]) =>
		(await select(graph, ...manifests))[4];

	expect(await found(manifest("project"))).toEqual(["Scripting", false]);
	expect(await found(manifest("project", one), manifest("a", two))).toEqual([
		"Scripting",
		"one.d.vba"
	]);
	expect(await found(manifest("project"), manifest("a", one), manifest("b", two))).toEqual([
		"Scripting",
		"two.d.vba"
	]);
});

test("does not use a file of another version", async () => {
	const project = manifest("project", { Scripting: "two.d.vba", Next: "next.d.vba" });
	const found = async (major: number, minor: number) =>
		(await select(graphOf(reference("Scripting", SCRIPTING, major, minor)), project))[4][1];
	expect(await found(1, 1)).toBe("two.d.vba");
	expect(await found(1, 3)).toBe(false);
	expect(await found(2, 0)).toBe("next.d.vba");
});

test("finds the file of another VBA project by its name", async () => {
	const graph = graphOf({ ...reference("Toolbox", "", 0), peer: true });
	expect((await select(graph, manifest("p", { toolbox: "peer.d.vba" })))[4][1]).toBe("peer.d.vba");
	expect((await select(graph, manifest("p", { Toolbox: "one.d.vba" })))[4][1]).toBe(false);
});

test("knows the other libraries of Office", async () => {
	const word = (minor: number) =>
		graphOf(reference("Word", "{00020905-0000-0000-C000-000000000046}", 8, minor));
	expect((await select(word(7), manifest("project")))[4]).toEqual(["Word", true]);
	expect((await select(word(99), manifest("project")))[4]).toEqual(["Word", false]);
});

test("lists the files that cannot be read", async () => {
	const dependency = manifest("package", { Scripting: "missing.d.vba" });
	const { libraries, unreadable } = await selectLibraries(graphOf(), manifest("p"), [dependency]);
	expect(libraries).toHaveLength(4);
	expect(unreadable).toEqual([{ path: join(dir, "missing.d.vba"), dependency: "package" }]);
});
