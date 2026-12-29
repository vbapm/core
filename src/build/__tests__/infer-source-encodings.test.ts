import { mkdirSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from "fs";
import * as iconv from "iconv-lite";
import { tmpdir } from "os";
import { dirname, join } from "path";
import { dir as fixtures } from "../../../tests/__fixtures__";
import { reset, setup } from "../../../tests/__helpers__/project";
import { loadManifest, writeManifest } from "../../manifest";
import { readFile } from "../../utils/fs";
import { codepageToLabel, getSystemCodepage } from "../encoding-sniffer";
import { Component } from "../component";
import {
	declareSourceEncodings,
	detectEncoding,
	inferEncodings,
	normalizeCode
} from "../infer-source-encodings";
import { loadFromProject } from "../load-from-project";

const LOCAL = "windows-1252";
const fixture = (path: string) => readFileSync(join(fixtures, "multilingual", path));
const vba = (name: string, comment: string) =>
	`Attribute VB_Name = "${name}"\r\n' ${comment}\r\nPublic Sub Run()\r\nEnd Sub\r\n`;
const encode = (comment: string, encoding: string, name = "Module1") =>
	Buffer.from(iconv.encode(vba(name, comment), encoding));

const ascii = encode("Plain", "utf-8");
const utf8 = encode("Déjà vu", "utf-8");
const western = encode("Déjà vu", "cp1252");
const cyrillic = fixture("cp1251/src/RussianExample.bas"); // Trusted guess
const doubtful = fixture("cp1251/src/SerbianExample.bas"); // Doubtful guess
const japanese = fixture("cp932/src/JapaneseExample.bas"); // Trusted guess

const infer = (files: Record<string, Buffer>, declared: string[] = [], exported: Buffer[] = []) => {
	const result = inferEncodings(new Map(Object.entries(files)), declared, {
		label: LOCAL,
		code: new Set(exported.map(data => normalizeCode(iconv.decode(data, LOCAL))))
	});
	return {
		default: result.default,
		exceptions: Object.fromEntries(result.exceptions),
		undetermined: [...result.undetermined.keys()]
	};
};

describe("detectEncoding", () => {
	test("identifies ASCII, BOMs and valid UTF-8 with certainty", () => {
		const bom = (bytes: number[], data: Buffer) => Buffer.concat([Buffer.from(bytes), data]);
		const utf16 = Buffer.from("é", "utf16le");

		expect(detectEncoding(ascii)).toEqual({ kind: "ascii" });
		expect(detectEncoding(utf8)).toEqual({ kind: "certain", label: "utf-8" });
		expect(detectEncoding(bom([0xef, 0xbb, 0xbf], utf8))).toEqual({
			kind: "certain",
			label: "utf-8-bom"
		});
		expect(detectEncoding(bom([0xff, 0xfe], utf16))).toEqual({
			kind: "certain",
			label: "utf-16le"
		});
		expect(detectEncoding(bom([0xfe, 0xff], Buffer.from(utf16).swap16()))).toEqual({
			kind: "certain",
			label: "utf-16be"
		});
	});

	test("guesses a Windows codepage otherwise", () => {
		expect(detectEncoding(japanese)).toMatchObject({
			kind: "codepage",
			guess: { label: "windows-932" }
		});
	});
});

describe("inferEncodings", () => {
	test("defaults to UTF-8 without files or with ASCII files only", () => {
		const expected = { default: "utf-8", exceptions: {}, undetermined: [] };
		expect(infer({})).toEqual(expected);
		expect(infer({ a: ascii })).toEqual(expected);
	});

	test("treats ASCII as a subset of UTF-8", () => {
		expect(infer({ a: ascii, b: ascii, c: utf8 })).toEqual({
			default: "utf-8",
			exceptions: {},
			undetermined: []
		});
	});

	test("does not treat ASCII as a subset of UTF-16", () => {
		const utf16 = Buffer.concat([Buffer.from([0xff, 0xfe]), Buffer.from("é", "utf16le")]);
		expect(infer({ a: ascii, b: utf16 })).toEqual({
			default: "utf-16le",
			exceptions: { a: "utf-8" },
			undetermined: []
		});
	});

	test("assumes the local codepage when the guess is weak", () => {
		// jschardet's best guess for this French file is Cyrillic
		const french = fixture("cp1252/src/Bonjour.bas");
		expect(infer({ a: french, b: western })).toEqual({
			default: LOCAL,
			exceptions: {},
			undetermined: []
		});
	});

	test("trusts a strong guess over the local codepage", () => {
		expect(infer({ a: japanese }).default).toBe("windows-932");
	});

	test("applies the codepage of trusted files to doubtful ones", () => {
		expect(infer({ a: cyrillic, b: doubtful })).toEqual({
			default: "windows-1251",
			exceptions: {},
			undetermined: []
		});
	});

	test("uses the most common encoding and lists the exceptions", () => {
		expect(infer({ a: western, b: western, c: utf8, d: japanese })).toEqual({
			default: LOCAL,
			exceptions: { c: "utf-8", d: "windows-932" },
			undetermined: []
		});
	});

	test("counts declared encodings, whatever their spelling", () => {
		expect(infer({ a: utf8 }, ["cp932", "windows-932"])).toEqual({
			default: "windows-932",
			exceptions: { a: "utf-8" },
			undetermined: []
		});
	});

	test("prefers UTF-8 in a tie", () => {
		expect(infer({ a: western, b: utf8 })).toEqual({
			default: "utf-8",
			exceptions: { a: LOCAL },
			undetermined: []
		});
	});

	test("does not decide when a doubtful guess contradicts the local codepage", () => {
		expect(infer({ a: doubtful, b: western }).undetermined).toEqual(["a"]);
	});

	test("is certain of the local codepage when the file matches the export", () => {
		// Without the match, jschardet's guess decides
		expect(infer({ a: japanese }).default).toBe("windows-932");
		expect(infer({ a: japanese }, [], [japanese]).default).toBe(LOCAL);
		expect(infer({ a: doubtful }).undetermined).toEqual(["a"]);
		expect(infer({ a: doubtful }, [], [doubtful])).toEqual({
			default: LOCAL,
			exceptions: {},
			undetermined: []
		});
	});

	test("ignores line endings and trailing whitespace when matching the export", () => {
		const unix = Buffer.from(doubtful.toString("latin1").replace(/\r\n/g, "  \n"), "latin1");
		expect(infer({ a: unix }, [], [doubtful]).undetermined).toEqual([]);
	});

	test("requires the whole file to match the export", () => {
		const edited = Buffer.concat([doubtful, Buffer.from("' Edited\r\n")]);
		expect(infer({ a: edited }, [], [doubtful]).undetermined).toEqual(["a"]);
	});

	test("prefers UTF-8 over a match with an export of garbled text", () => {
		expect(infer({ a: utf8 }, [], [utf8]).default).toBe("utf-8");
	});

	test("does not decide when the bytes are invalid in the local codepage", () => {
		// 0x81 is not assigned in windows-1252
		expect(infer({ a: Buffer.from([0x41, 0x81, 0x41]) }).undetermined).toEqual(["a"]);
	});
});

describe("declareSourceEncodings", () => {
	const system = codepageToLabel(getSystemCodepage());
	let root: string;

	beforeEach(() => {
		root = mkdtempSync(join(tmpdir(), "vbapm-infer-"));
	});
	afterEach(() => {
		reset();
		rmSync(root, { recursive: true, force: true });
	});

	const prepare = async (toml: string, files: Record<string, Buffer>) => {
		for (const [path, data] of Object.entries(files)) {
			mkdirSync(dirname(join(root, path)), { recursive: true });
			writeFileSync(join(root, path), data);
		}
		writeFileSync(
			join(root, "vbaproject.toml"),
			`[package]\nname = "x"\nversion = "1.0.0"\nauthors = ["T"]\n\n${toml}`
		);
		return setup(root);
	};

	test("keeps a declared encoding", async () => {
		const { project } = await prepare('[source]\nencoding = "cp1252"\n', { "src/A.bas": utf8 });
		expect(await declareSourceEncodings(project, [])).toBe(false);
		expect(project.manifest.srcProperties?.encoding).toBe("cp1252");
	});

	test("declares UTF-8 before the first extract", async () => {
		const { project } = await prepare('[source.files]\nModules = "src/**/*.bas"\n', {});
		expect(await declareSourceEncodings(project, [])).toBe(true);
		expect(project.manifest.srcProperties?.encoding).toBe("utf-8");
	});

	test.each([
		["wildcard", 'Modules = "src/*.bas"'],
		["individual entries", 'A = "src/A.bas"\nB = "src/B.bas"\nC = "src/C.bas"']
	])("declares a manifest that builds correctly with %s", async (_name, entries) => {
		const { project } = await prepare(`[source.files]\n${entries}\n`, {
			"src/A.bas": encode("Déjà vu", "utf-8", "A"),
			"src/B.bas": encode("Größe", "utf-8", "B"),
			"src/C.bas": Buffer.from(
				japanese.toString("latin1").replace(/VB_Name = "\w+"/, 'VB_Name = "C"'),
				"latin1"
			)
		});

		await declareSourceEncodings(project, []);
		await writeManifest(project.manifest, root);

		const toml = (await readFile(join(root, "vbaproject.toml"))).toString();
		expect(toml).toMatch(/^\[source\]\r?\nencoding = "utf-8"/m);
		const manifest = await loadManifest(root);
		expect(manifest.srcProperties?.encoding).toBe("utf-8");
		expect(manifest.src.find(source => source.name === "C")?.encoding).toBe("windows-932");

		const graph = await loadFromProject({ ...project, manifest }, []);
		const code = Object.fromEntries(graph.components.map(({ name, code }) => [name, code]));
		expect(Object.keys(code).sort()).toEqual(["A", "B", "C"]);
		expect(code.A).toContain("Déjà vu");
		expect(code.B).toContain("Größe");
		expect(code.C).toContain("日本語");
	});

	test("keeps verify-encoding when it updates the manifest", async () => {
		const { project } = await prepare(
			'[source.files]\nA = { path = "src/A.bas", encoding = "cp1252", verify-encoding = false }\n',
			{ "src/A.bas": encode("Ã©", "cp1252", "A") }
		);

		expect(await declareSourceEncodings(project, [])).toBe(true);
		await writeManifest(project.manifest, root);

		const manifest = await loadManifest(root);
		expect(manifest.srcProperties?.encoding).toBeDefined();
		expect(manifest.src[0]).toMatchObject({ encoding: "cp1252", verifyEncoding: false });
	});

	test("compares the files with the exported components", async () => {
		const { project } = await prepare('[source.files]\nA = "src/A.bas"\n', {
			"src/A.bas": japanese
		});
		const exported = new Component("module", japanese, getSystemCodepage());

		await declareSourceEncodings(project, [exported]);

		expect(project.manifest.srcProperties?.encoding).toBe(system);
	});

	test("covers [dev-src], which uses the same default", async () => {
		const { project } = await prepare(
			'[source.files]\nA = "src/A.bas"\n\n[dev-src]\nTests = "dev/*.bas"\n',
			{ "src/A.bas": encode("Déjà vu", "utf-8"), "dev/B.bas": japanese }
		);
		await declareSourceEncodings(project, []);

		expect(project.manifest.srcProperties?.encoding).toBe("utf-8");
		expect(project.manifest.devSrc.map(source => source.encoding)).toContain("windows-932");
	});

	test("changes nothing when an encoding cannot be determined", async () => {
		const { project } = await prepare('[source.files]\nModules = "src/*.bas"\n', {
			"src/A.bas": utf8,
			"src/B.bas": Buffer.concat([ascii, Buffer.from([0x81, 0x20])])
		});
		const before = JSON.stringify(project.manifest);

		await expect(declareSourceEncodings(project, [])).rejects.toThrow(/src[\\/]B\.bas/);
		expect(JSON.stringify(project.manifest)).toBe(before);
	});

	test("asks for a declaration when the entry name is taken by the wildcard", async () => {
		const { project } = await prepare('[source.files]\nA = "src/*.bas"\n', {
			"src/A.bas": encode("Déjà vu", "utf-8", "A"),
			"src/B.bas": japanese,
			"src/C.bas": japanese
		});

		await expect(declareSourceEncodings(project, [])).rejects.toThrow(/src[\\/]A\.bas/);
	});
});
