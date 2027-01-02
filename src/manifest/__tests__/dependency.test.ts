import {
	formatDependencies,
	GitDependency,
	isSameGitDependency,
	normalizeGitUrl,
	parseDependency
} from "../dependency";

const URL = "https://github.com/vbapm/declarations";
const parse = (value: object) => parseDependency("a", { git: URL, ...value }, "/project");

test("keeps git dependencies as they are in the manifest", () => {
	for (const value of [
		{ git: URL },
		{ git: `${URL}.git`, branch: "next" },
		{ git: URL, tag: "v1.0.0", directory: "libraries/Scripting" },
		{ git: URL, rev: "a1b2c3d" }
	]) {
		const dependency = parseDependency("a", value, "/project");
		expect(dependency).toEqual({ name: "a", ...value });
		expect(formatDependencies([dependency], "/project")).toEqual({ a: value });
	}
});

test("accepts commit as another name of rev", () => {
	const value = { git: URL, commit: "a1b2c3d" };
	const dependency = parse({ commit: "a1b2c3d" }) as GitDependency;
	expect(dependency.rev).toBe("a1b2c3d");
	// The name in the manifest does not change when vbapm writes it
	expect(formatDependencies([dependency], "/project")).toEqual({ a: value });

	const rev = "a1b2c3d4e8086a7a761f00bead7460852d6b6020";
	expect(isSameGitDependency(dependency, { name: "a", git: URL, rev })).toBe(true);

	expect(() => parse({ commit: "main" })).toThrow(/commit must be/);
	expect(() => parse({ commit: 1234567 })).toThrow(/commit must be text/);
	for (const other of [{ rev: "a1b2c3d" }, { tag: "v1" }, { branch: "next" }]) {
		expect(() => parse({ commit: "a1b2c3d", ...other })).toThrow(/only one of/);
	}
});

test("throws for invalid git dependencies", () => {
	expect(() => parse({ tag: "v1", branch: "next" })).toThrow(/only one of/);
	expect(() => parse({ rev: "main" })).toThrow(/rev/);
	for (const value of [{ rev: 1234567 }, { tag: 1.5 }, { branch: true }, { git: 1 }]) {
		expect(() => parse(value)).toThrow(/must be text/);
	}
	for (const directory of ["../other", "/other", "a/../../b", "C:/other", "a\\..\\..\\b", ""]) {
		expect(() => parse({ directory })).toThrow(/directory/);
	}
	expect(parse({ directory: "./libraries//Scripting/" })).toMatchObject({
		directory: "libraries/Scripting"
	});
});

test("writes the address of a repository in one way", () => {
	for (const value of [URL, `${URL}/`, `${URL}///`, `${URL}.git`, `${URL}.git/`]) {
		expect(normalizeGitUrl(value)).toBe(URL);
	}
	expect(normalizeGitUrl("///")).toBe("");
});

test("compares a git dependency with the locked one", () => {
	const rev = "06b6c45a2e8086a7a761f00bead7460852d6b602";
	const isSame = (current: Partial<GitDependency>, locked: Partial<GitDependency>) =>
		isSameGitDependency(
			{ name: "a", git: URL, ...current },
			{ name: "a", git: URL, rev, ...locked }
		);

	expect(isSame({ tag: "v1" }, { tag: "v1" })).toBe(true);
	expect(isSame({ tag: "v2" }, { tag: "v1" })).toBe(false);
	expect(isSame({ branch: "a" }, { branch: "a" })).toBe(true);
	expect(isSame({ branch: "a" }, { tag: "a" })).toBe(false);
	expect(isSame({ rev: "06B6C45" }, {})).toBe(true);
	expect(isSame({ rev: "16b6c45" }, {})).toBe(false);
	// The default branch is not the same as a commit or a branch that was chosen
	expect(isSame({}, { branch: "HEAD" })).toBe(true);
	expect(isSame({}, {})).toBe(false);
	expect(isSame({}, { branch: "main" })).toBe(false);

	expect(isSame({ tag: "v1", git: `${URL}.git` }, { tag: "v1" })).toBe(true);
	expect(isSame({ tag: "v1", git: `${URL}2` }, { tag: "v1" })).toBe(false);
	expect(isSame({ tag: "v1", directory: "b" }, { tag: "v1", directory: "b" })).toBe(true);
	expect(isSame({ tag: "v1", directory: "b" }, { tag: "v1" })).toBe(false);
});
