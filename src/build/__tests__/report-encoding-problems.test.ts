import { existsSync, mkdirSync, mkdtempSync, rmSync, writeFileSync } from "fs";
import * as iconv from "iconv-lite";
import { tmpdir } from "os";
import { dirname, join } from "path";
import { dir as fixtures } from "../../../tests/__fixtures__";
import { reset, setup } from "../../../tests/__helpers__/project";
import { env } from "../../env";
import { loadManifest } from "../../manifest";
import { loadFromProject } from "../load-from-project";
import { ENCODING_CHECK_GUIDE } from "../report-encoding-problems";

let root: string;
beforeEach(() => {
	root = mkdtempSync(join(tmpdir(), "vbapm-verify-"));
});
afterEach(() => {
	jest.restoreAllMocks();
	reset();
	rmSync(root, { recursive: true, force: true });
});

const write = (path: string, data: Buffer | string) => {
	mkdirSync(dirname(join(root, path)), { recursive: true });
	writeFileSync(join(root, path), data);
};
const vba = (path: string, name: string, comment: string, encoding: string) =>
	write(
		path,
		Buffer.from(iconv.encode(`Attribute VB_Name = "${name}"\r\n' ${comment}\r\n`, encoding))
	);
const HEADER = '[package]\nname = "x"\nversion = "1.0.0"\nauthors = ["T"]\n\n';
const manifest = (toml: string) => write("vbaproject.toml", HEADER + toml);

const build = async (options = {}) => {
	reset();
	const { project, dependencies } = await setup(root);
	return loadFromProject(project, dependencies, options);
};
const buildError = async () => {
	try {
		await build();
	} catch (error) {
		return error as Error & { code: string };
	}
	throw new Error("Expected the build to fail");
};

/** Lines after "vbaproject.toml:", which the user can copy. */
const suggestedToml = (message: string) =>
	message.split("vbaproject.toml:\n\n")[1].split("\n\nIf ")[0].replace(/^ {2}/gm, "");

test("explains the problem and suggests an entry that makes the build pass", async () => {
	manifest('[source]\nencoding = "cp1252"\n\n[source.files]\nModules = "src/*.bas"\n');
	vba("src/Greeting.bas", "Greeting", "é 😊", "utf-8");

	const { code, message } = await buildError();
	expect(code).toBe("source-encoding-mismatch");
	expect(message).toBe(
		`The content of these source files does not match their declared encoding:

  src/Greeting.bas:2
    Declared as "cp1252" in [source].
    It is saved as "utf-8".
    It contains characters that do not exist in "cp1252": 😊 (U+1F60A)

An editor, a coding agent or another tool may have saved them in another encoding.
To build them as they are, declare their actual encoding in vbaproject.toml:

  [source.files]
  Greeting = { path = "src/Greeting.bas", encoding = "utf-8" }

If you have checked a file and it is correct as it is, see:
https://github.com/vbapm/core/blob/main/docs/guides/encoding-check.md`
	);

	manifest(`[source]\nencoding = "cp1252"\n\n${suggestedToml(message)}\nModules = "src/*.bas"\n`);
	expect((await build()).components[0].code).toContain("é 😊");
});

test("reports all files at once, in both sections", async () => {
	manifest(
		'[source]\nencoding = "utf-8"\n\n[source.files]\nA = "src/A.bas"\nB = "src/B.bas"\n' +
			'C = { path = "src/C.bas", encoding = "ascii" }\n\n[dev-src]\nTests = "dev/*.bas"\n'
	);
	vba("src/A.bas", "A", "Déjà vu", "cp1252");
	vba("src/B.bas", "B", "Déjà vu", "utf-8");
	vba("src/C.bas", "C", "Déjà vu", "utf-8");
	vba("dev/Démo.bas", "Démo", "Déjà vu", "cp1252");

	const { message } = await buildError();
	expect(message).toContain('src/A.bas:2\n    Declared as "utf-8" in [source].');
	expect(message).toContain('src/C.bas:2\n    Declared as "ascii" in [source.files] "C".');
	expect(message).not.toContain("src/B.bas");

	const suggested = suggestedToml(message);
	write("suggested/vbaproject.toml", `${HEADER}[source]\nencoding = "utf-8"\n\n${suggested}`);
	const parsed = await loadManifest(join(root, "suggested"));
	expect(parsed.src.map(({ name, encoding }) => [name, encoding])).toEqual([
		["A", "windows-1252"],
		["C", "utf-8"]
	]);
	expect(parsed.devSrc.map(({ name, encoding }) => [name, encoding])).toEqual([
		["Démo", "windows-1252"]
	]);
});

test("suggests both solutions when all characters exist in the declared encoding", async () => {
	manifest('[source]\nencoding = "cp1252"\n\n[source.files]\nA = "src/A.bas"\n');
	vba("src/A.bas", "A", "Déjà vu", "utf-8");
	expect((await buildError()).message).toContain("Save them in their declared encoding, or");
});

test("does not suggest an entry that cannot fix the file", async () => {
	manifest('[source]\nencoding = "cp1252"\n\n[source.files]\nA = "src/A.bas"\n');
	vba("src/A.bas", "A", "D\uFFFDj\uFFFD vu", "utf-8");

	const { message } = await buildError();
	expect(message).toContain("restore the file from version control");
	expect(message).not.toContain("vbaproject.toml:");
});

test("explains the encoding of files whose name cannot be read", async () => {
	manifest('[source]\nencoding = "utf-8"\n\n[source.files]\nA = "src/A.bas"\nB = "src/B.bas"\n');
	const bom = Buffer.from([0xff, 0xfe]);
	write("src/A.bas", Buffer.concat([bom, Buffer.from("' Plain", "utf16le")]));
	vba("src/B.bas", "B", "Plain", "utf-8");
	expect((await buildError()).message).toContain('It is saved as "utf-16le".');
});

test.each([
	["utf-16le", "Save it in its declared encoding, with a BOM."],
	["utf-8", "Save it in its declared encoding."]
])("rejects UTF-16 without a BOM declared as %s", async (declared, solution) => {
	manifest(
		`[source.files]\nA = { path = "src/A.bas", encoding = "${declared}", verify-encoding = false }\n`
	);
	vba("src/A.bas", "A", "Plain", "utf-16le");

	const { message } = await buildError();
	expect(message).toContain('It is saved as "utf-16le" without a byte order mark (BOM)');
	expect(message).toContain(solution);
	expect(message).not.toContain("vbaproject.toml:");
});

test("ignores [dev-src] in a release build", async () => {
	manifest('[source]\nencoding = "utf-8"\n\n[dev-src]\nA = "dev/A.bas"\n');
	vba("dev/A.bas", "A", "Déjà vu", "cp1252");
	await expect(build({ release: true })).resolves.toBeDefined();
});

describe("link to the guide", () => {
	const mixed = Buffer.concat([iconv.encode("' é\r\n", "cp1252"), Buffer.from("' là 😊")]);
	const utf16 = Buffer.from("' é", "utf16le");

	test("points to an existing file", () => {
		const [, path] = ENCODING_CHECK_GUIDE.split("/blob/main/");
		expect(existsSync(join(fixtures, "../..", path))).toBe(true);
	});

	test.each([
		["UTF-8 as a codepage", "cp1252", Buffer.from("' é"), true],
		["mixed lines", "cp1252", mixed, true],
		["U+FFFD in a codepage", "cp1252", Buffer.from("' \uFFFD"), true],
		["bytes that are invalid in UTF-8", "utf-8", iconv.encode("' é", "cp1252"), false],
		["the BOM of another encoding", "cp1252", Buffer.from("\uFEFF' é"), false],
		["UTF-16 without a BOM", "utf-16le", utf16, false],
		["non-ASCII characters in ASCII", "ascii", Buffer.from("' é"), false]
	])("is shown if verify-encoding can hide the error: %s", async (_name, encoding, data, shown) => {
		const isLinked = async (extra = "") => {
			manifest(`[source.files]\nA = { path = "src/A.bas", encoding = "${encoding}"${extra} }\n`);
			const { message } = await buildError();
			expect(message).not.toContain("verify-encoding");
			return message.includes(ENCODING_CHECK_GUIDE);
		};
		write("src/A.bas", Buffer.from(data));

		expect(await isLinked()).toBe(shown);
		if (!shown) expect(await isLinked(", verify-encoding = false")).toBe(false);
	});
});

describe("verify-encoding = false", () => {
	const entry = (encoding: string) =>
		`{ path = "src/A.bas", encoding = "${encoding}", verify-encoding = false }`;

	test("accepts content that is valid in the declared encoding", async () => {
		manifest(`[source.files]\nA = ${entry("cp1252")}\n`);
		vba("src/A.bas", "A", "Replace Ã© with e", "cp1252");
		expect((await build()).components[0].code).toContain("Replace Ã© with e");
	});

	test("hides uncertain warnings, which mention it", async () => {
		const log = jest.spyOn(env.reporter, "log");
		const output = () => log.mock.calls.map(([, message]) => message).join("\n");
		vba("src/A.bas", "A", "模", "cp936");

		manifest('[source.files]\nA = { path = "src/A.bas", encoding = "cp936" }\n');
		await build();
		expect(output()).toContain("verify-encoding = false");

		log.mockClear();
		manifest(`[source.files]\nA = ${entry("cp936")}\n`);
		await build();
		expect(output()).not.toContain("WARN");
	});

	test("still rejects content that would lose characters", async () => {
		manifest(`[source.files]\nA = ${entry("utf-8")}\n`);
		vba("src/A.bas", "A", "Déjà vu", "cp1252");
		const { message } = await buildError();
		expect(message).toContain('It is probably saved as "windows-1252".');
		expect(message).not.toContain("verify-encoding");
	});

	test("does not apply to other files", async () => {
		manifest(
			`[source]\nencoding = "cp1252"\n\n[source.files]\nA = ${entry("cp1252")}\nB = "src/B.bas"\n`
		);
		vba("src/A.bas", "A", "é", "utf-8");
		vba("src/B.bas", "B", "é", "utf-8");
		const { message } = await buildError();
		expect(message).toContain("src/B.bas");
		expect(message).not.toContain("src/A.bas");
		expect(message).not.toContain("verify-encoding");
	});

	test("can be set on a wildcard and overridden by an individual entry", async () => {
		manifest(
			'[source]\nencoding = "cp1252"\n\n[source.files]\n' +
				'Modules = { path = "src/*.bas", verify-encoding = false }\n' +
				'B = { path = "src/B.bas", verify-encoding = true }\nC = "src/C.bas"\n'
		);
		for (const name of ["A", "B", "C"]) vba(`src/${name}.bas`, name, "é", "utf-8");
		const { message } = await buildError();
		expect(message.match(/src\/\w\.bas:2/g)).toEqual(["src/B.bas:2"]);
	});
});

test("only warns about uncertain problems and dependencies", async () => {
	manifest(
		'[source]\nencoding = "cp1252"\n\n[source.files]\nA = "src/A.bas"\n\n' +
			'[dependencies]\ndep = { path = "dep" }\n'
	);
	vba("src/A.bas", "A", "CAFÉ\u00a0!", "cp1252");
	write(
		"dep/vbaproject.toml",
		'[package]\nname = "dep"\nversion = "1.0.0"\nauthors = ["T"]\n\n' +
			'[source]\nencoding = "cp1252"\n\n[source.files]\nD = "src/D.bas"\n'
	);
	vba("dep/src/D.bas", "D", "Déjà vu", "utf-8");
	const log = jest.spyOn(env.reporter, "log");

	expect((await build()).components.map(({ name }) => name)).toEqual(["A", "D"]);

	const output = log.mock.calls.map(([, message]) => message).join("\n");
	expect(output).toContain('It could be saved as "utf-8" instead.');
	expect(output).toContain("dep/src/D.bas:2");
	expect(output).toContain('Declared as "cp1252" in [source] of "dep".');
});
