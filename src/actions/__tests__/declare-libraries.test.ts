import { jest } from "@jest/globals";
import { mkdtemp, realpath, rm, writeFile as writeDiskFile } from "fs/promises";
import { tmpdir } from "os";
import { basename, join } from "path";

const runPowerShell = jest.fn(async (_script: string, _args: string[]) => "");
await jest.unstable_mockModule("../../utils/powershell", () => ({ runPowerShell }));

const { env } = await import("../../env");
// Keeps in memory what is written
const { readFile, reset } = await import("../../utils/fs");
const { declareLibraries } = await import("../declare-libraries");

const { cwd, isWindows } = env;
let dir: string;

beforeEach(async () => {
	dir = await realpath(await mkdtemp(join(tmpdir(), "vbapm-declare-")));
	env.cwd = dir;
	env.isWindows = true;
	runPowerShell.mockClear();
});
afterEach(async () => {
	Object.assign(env, { cwd, isWindows });
	reset();
	await rm(dir, { recursive: true, force: true });
});

const path = () => join(dir, "vbaproject.toml");
const readManifest = async () => String(await readFile(path()));
const MANIFEST = `[project]
name = "a"
target = "xlsm"

[references]
Scripting = { version = "1.0", guid = "{420B2830-E718-11CF-893D-00A0C9054228}" }
ADODB = { version = "6.1", guid = "{B691E011-1797-432E-907A-4D8C69339129}" }
MSForms = { version = "2.0", guid = "{0D452EE1-E08F-101A-852E-02608C4D0BB4}" }
Toolbox = { peer = true, path = "Toolbox.xlam" }
`;
const DECLARATIONS = `
[declarations]
ADODB = "types/ADODB.d.vba"
`;
/** The name of the files that were written, and the version of the library. */
const written = () =>
	runPowerShell.mock.calls.map(([, args]) => [basename(args[1]), args[5], args[7]]);

test("describes the libraries without a file by default", async () => {
	await writeDiskFile(path(), MANIFEST + DECLARATIONS);
	expect(await declareLibraries()).toMatchObject([{ name: "Scripting" }]);
	expect(written()).toEqual([["Scripting.d.vba", "1", "0"]]);

	const toml = await readManifest();
	expect(toml).toContain('\nADODB = "types/ADODB.d.vba"\n');
	expect(toml).toContain('\nScripting = "declarations/Scripting.d.vba"\n');
	expect(await declareLibraries()).toEqual([]);
});

test("adds the section to the manifest", async () => {
	await writeDiskFile(path(), MANIFEST);
	await declareLibraries(["scripting"]);
	const toml = await readManifest();
	expect(toml).toContain('\n[declarations]\nScripting = "declarations/Scripting.d.vba"\n');
	expect(toml.startsWith(MANIFEST)).toBe(true);
});

test("updates the file of the manifest", async () => {
	await writeDiskFile(path(), MANIFEST + DECLARATIONS);
	const [{ path: file }] = await declareLibraries(["ADODB"]);
	expect(file.replace(/\\/g, "/")).toMatch(/\/types\/ADODB\.d\.vba$/);
	expect(written()).toEqual([["ADODB.d.vba", "6", "1"]]);
	expect(await readManifest()).toBe(MANIFEST + DECLARATIONS);
});

test("explains what cannot be described", async () => {
	await writeDiskFile(path(), MANIFEST);
	await expect(declareLibraries(["Word"])).rejects.toThrow(/"Word" is not in the \[references\]/);
	await expect(declareLibraries(["Toolbox"])).rejects.toThrow(/is a VBA project/);
	runPowerShell.mockRejectedValueOnce(new Error("Library not registered"));
	await expect(declareLibraries(["ADODB"])).rejects.toThrow(/version 6\.1/);
	expect(await readManifest()).toBe(MANIFEST);

	env.isWindows = false;
	await expect(declareLibraries()).rejects.toThrow(/only supported on Windows/);
});
