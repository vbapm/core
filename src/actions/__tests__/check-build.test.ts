import { existsSync } from "fs";
import { cp, mkdtemp, readdir, rm, writeFile } from "fs/promises";
import { tmpdir } from "os";
import { stripVTControlCharacters } from "util";
import { standard } from "../../../tests/__fixtures__";
import { env } from "../../env";
import { ErrorCode } from "../../errors";
import { reset } from "../../utils/fs";
import { join } from "../../utils/path";
import { checkBuild } from "../check-build";

const { cwd } = env;
let dir: string;
let log: jest.SpyInstance;
beforeEach(async () => {
	dir = await mkdtemp(join(tmpdir(), "vbapm-check-build-"));
	env.cwd = dir;
	log = jest.spyOn(env.reporter, "log").mockImplementation(() => {});
	await cp(join(standard, "targets/xlsm"), join(dir, "target"), { recursive: true });
	await manifest('target = "xlsm"');
	await source("A", "Sub B()", "End Sub");
});
afterEach(async () => {
	jest.restoreAllMocks();
	env.cwd = cwd;
	reset();
	await rm(dir, { recursive: true, force: true });
});

const manifest = (target = "", more = "") =>
	writeFile(
		join(dir, "vbaproject.toml"),
		`[package]\nname = "check"\nversion = "0.0.0"\nauthors = []\n${target}\n[source.files]\nA = "A.bas"\n${more}`
	);
const source = (name: string, ...lines: string[]) =>
	writeFile(
		join(dir, `${name}.bas`),
		[`Attribute VB_Name = "${name}"`, "Option Explicit", ...lines].join("\r\n")
	);
const logged = () => log.mock.calls.map(([, message]) => stripVTControlCharacters(message));

test("accepts valid code and writes nothing in the project", async () => {
	const before = await readdir(dir);
	await checkBuild();
	expect(logged().pop()).toBe("No problems found.");
	expect(await readdir(dir)).toEqual(before);
});

test("fails after listing the problems", async () => {
	await source("A", "Sub B()", "Missing = 1", "End Sub");
	await expect(checkBuild()).rejects.toMatchObject({ code: ErrorCode.BuildCheckFailed });
	expect(logged().pop()).toContain("A.bas:4:1: `Missing` is not declared");
	expect(existsSync(join(dir, "build"))).toBe(false);
});

test("checks development files unless it is for a release", async () => {
	await manifest('target = "xlsm"', '[dev-src]\nDev = "Dev.bas"\n');
	await source("Dev", "Sub C()", "x = (", "End Sub");
	await expect(checkBuild()).rejects.toMatchObject({ code: ErrorCode.BuildCheckFailed });
	await checkBuild({ release: true });
});

test("fails if the files cannot be checked together", async () => {
	const error = new WebAssembly.RuntimeError("unreachable");
	jest.spyOn(TextEncoder.prototype, "encode").mockImplementationOnce(() => {
		throw error;
	});
	await expect(checkBuild()).rejects.toMatchObject({
		code: ErrorCode.BuildCheckFailed,
		message: expect.stringContaining("could not be checked together")
	});
	expect(logged()).not.toContain("No problems found.");
});

test("needs the files of the target", async () => {
	await rm(join(dir, "target"), { recursive: true });
	await expect(checkBuild()).rejects.toMatchObject({ code: ErrorCode.TargetNotFound });
});

test("needs the type of a blank target", async () => {
	await manifest();
	await expect(checkBuild()).rejects.toMatchObject({ code: ErrorCode.TargetNoDefault });
	await expect(checkBuild({ target: "docx" })).rejects.toMatchObject({
		code: ErrorCode.AddinUnsupportedType
	});
	await checkBuild({ target: "xlsm" });
});
