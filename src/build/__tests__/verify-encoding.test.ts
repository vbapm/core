import { readdirSync, readFileSync } from "fs";
import * as iconv from "iconv-lite";
import { join } from "path";
import { dir as fixtures } from "../../../tests/__fixtures__";
import { verifyEncoding } from "../verify-encoding";

const LOCAL = "windows-1252";
const multilingual = join(fixtures, "multilingual");
const encode = (text: string, encoding: string) => Buffer.from(iconv.encode(text, encoding));
const code = (comment: string) => `Attribute VB_Name = "Module1"\r\n' ${comment}\r\nSub Run()\r\n`;
const verify = (data: Buffer, declared: string, local = LOCAL) =>
	verifyEncoding(data, declared, local);
const bom = (bytes: number[], data: Buffer) => Buffer.concat([Buffer.from(bytes), data]);
const UTF8_BOM = [0xef, 0xbb, 0xbf];

const labels = [
	"ascii",
	"utf-8",
	"utf-8-bom",
	...[874, 932, 936, 949, 950].map(codepage => `windows-${codepage}`),
	...Array.from({ length: 9 }, (_, index) => `windows-${1250 + index}`)
];

describe("accepts", () => {
	test.each(labels)("an ASCII file declared as %s", label => {
		expect(verify(encode(code("Plain"), "utf-8"), label)).toBeUndefined();
	});

	const files = readdirSync(multilingual)
		.filter(name => name.startsWith("cp"))
		.flatMap(name => {
			const src = join(multilingual, name, "src");
			return readdirSync(src).map(file => [name, file, join(src, file)]);
		});
	test.each(files)("the %s fixture %s, whatever the local codepage", (label, _file, path) => {
		const data = readFileSync(path);
		expect(verify(data, label)).toBeUndefined();
		expect(verify(data, label, label.replace("cp", "windows-"))).toBeUndefined();
	});

	test.each(["utf-8", "utf-8-bom"])("UTF-8 with or without a BOM as %s", label => {
		const data = encode(code("Déjà vu 😊"), "utf-8");
		expect(verify(data, label)).toBeUndefined();
		expect(verify(bom(UTF8_BOM, data), label)).toBeUndefined();
	});

	test("UTF-16 with a BOM", () => {
		const le = Buffer.from(code("Déjà vu 日本語"), "utf16le");
		const be = Buffer.from(le).swap16();
		expect(verify(bom([0xff, 0xfe], le), "utf-16le")).toBeUndefined();
		expect(verify(bom([0xfe, 0xff], be), "utf-16be")).toBeUndefined();
	});

	test("empty files and unsupported labels, which are reported elsewhere", () => {
		expect(verify(Buffer.alloc(0), "utf-16le")).toBeUndefined();
		expect(verify(encode("é", "utf-8"), "cp1525")).toBeUndefined();
	});

	// Several lines, so that some of them are valid UTF-8 by accident
	test.each([
		["windows-1252", "CAFÉ\u00a0!\r\n' « été »\r\n' terminé\u00a0»"],
		["windows-874", "แบบ\r\n' สวัสดี"],
		["windows-932", "ﾃｱ\r\n' 日本語"],
		["windows-936", "模\r\n' 你好\r\n' 位\r\n' 小"],
		["windows-949", "표\r\n' 안녕"],
		["windows-950", "名稱\r\n' 日期\r\n' 合計"]
	])("%s lines that happen to be valid UTF-8", (label, comment) => {
		expect(verify(encode(code(comment), label), label)).toBeUndefined();
	});
});

describe("rejects", () => {
	const saved = (label: string, certain = true) => ({
		severity: "error",
		reason: "mismatch",
		actual: { label, certain }
	});

	test("UTF-8 declared as a Windows codepage, and lists the missing characters", () => {
		const data = encode(code("Déjà vu 😊 日"), "utf-8");
		expect(verify(data, "windows-1252")).toEqual({
			...saved("utf-8"),
			line: 2,
			unsupported: ["😊", "日"],
			isGuess: true
		});
		expect(verify(encode(code("é"), "utf-8"), "cp1252")).toMatchObject({ unsupported: [] });
	});

	test.each([
		["windows-1251", "Привет"],
		["windows-1252", "日本"],
		["windows-1252", "→"],
		["windows-874", "สวัสดี"],
		["windows-932", "日本語"],
		["windows-936", "你好"],
		["windows-949", "안녕"],
		["windows-950", "你好"],
		["windows-936", "😊"]
	])("UTF-8 declared as %s: %s", (label, comment) => {
		expect(verify(encode(code(comment), "utf-8"), label)).toMatchObject(saved("utf-8"));
	});

	test.each([
		["UTF-8", "windows-1252", UTF8_BOM, "utf-8", "utf-8-bom"],
		["UTF-16 LE", "utf-8", [0xff, 0xfe], "utf-16le", "utf-16le"],
		["UTF-16 LE", "utf-16be", [0xff, 0xfe], "utf-16le", "utf-16le"],
		["UTF-16 BE", "windows-1252", [0xfe, 0xff], "utf-16be", "utf-16be"]
	])("a %s BOM when %s is declared", (_name, declared, bytes, encoding, actual) => {
		expect(verify(bom(bytes, encode(code("é"), encoding)), declared)).toMatchObject(saved(actual));
	});

	test.each(["Plain", "é", "日".repeat(200), "々".repeat(200)])(
		"UTF-16 without a BOM, even if it is declared as such: %.5s",
		comment => {
			const le = Buffer.from(code(comment), "utf16le");
			const be = Buffer.from(le).swap16();
			const missingBom = (label: string) => ({
				severity: "error",
				reason: "missing-bom",
				actual: { label, certain: true },
				isGuess: false
			});
			for (const declared of ["utf-16le", "utf-16be"]) {
				expect(verify(le, declared)).toMatchObject(missingBom("utf-16le"));
				expect(verify(be, declared)).toMatchObject(missingBom("utf-16be"));
			}
		}
	);

	test("UTF-16 without a BOM declared as another encoding", () => {
		const data = Buffer.from(code("Plain"), "utf16le");
		for (const declared of ["utf-8", "ascii", "windows-1252"]) {
			expect(verify(data, declared)).toMatchObject({ severity: "error", reason: "missing-bom" });
		}
	});

	test("other encodings declared as UTF-16", () => {
		expect(verify(encode(code("Plain"), "utf-8"), "utf-16le")).toMatchObject(saved("utf-8"));
		expect(verify(encode(code("é"), "cp1252"), "utf-16le")).toMatchObject(
			saved("windows-1252", false)
		);
	});

	test("non-ASCII characters declared as ASCII", () => {
		expect(verify(encode(code("é"), "utf-8"), "ascii")).toEqual({
			...saved("utf-8"),
			line: 2,
			unsupported: ["é"],
			isGuess: false
		});
		expect(verify(encode(code("é"), "cp1252"), "ascii")).toMatchObject({
			...saved("windows-1252", false),
			line: 2
		});
	});

	test("a Windows codepage declared as UTF-8, with the same guess as extract", () => {
		expect(verify(encode(code("Déjà vu"), "cp1252"), "utf-8")).toMatchObject({
			...saved("windows-1252", false),
			line: 2
		});
		const japanese = readFileSync(join(multilingual, "cp932/src/JapaneseExample.bas"));
		expect(verify(japanese, "utf-8")).toMatchObject(saved("windows-932", false));
	});

	test("invalid UTF-8 without a guess if it is not reliable", () => {
		const serbian = readFileSync(join(multilingual, "cp1251/src/SerbianExample.bas"));
		const problem = verify(serbian, "utf-8");
		expect(problem).toMatchObject({ severity: "error", reason: "mismatch" });
		expect(problem?.actual).toBeUndefined();
	});

	test("files that mix UTF-8 with another encoding", () => {
		const data = Buffer.concat([
			encode(code("Déjà"), "cp1252"),
			encode("' vu là-bas 😊\r\n", "utf-8")
		]);
		expect(verify(data, "windows-1252")).toMatchObject({
			severity: "error",
			reason: "mixed",
			line: 4
		});
		expect(verify(data, "utf-8")).toMatchObject({ severity: "error", reason: "mixed", line: 2 });
	});

	test("characters that were already lost, unless they are valid in UTF-8", () => {
		const data = encode(code("D\uFFFDj\uFFFD vu"), "utf-8");
		expect(verify(data, "windows-1252")).toMatchObject({
			severity: "error",
			reason: "lost",
			line: 2
		});
		expect(verify(data, "utf-8")).toMatchObject({ severity: "warning", reason: "lost", line: 2 });
	});

	test("bytes that the codepage does not assign", () => {
		const data = Buffer.concat([encode(code("x"), "ascii"), Buffer.from([0x81, 0x20])]);
		const problem = { reason: "mismatch", line: 4 };
		expect(verify(data, "windows-1252", "windows-932")).toMatchObject({
			...problem,
			severity: "error"
		});
		// Excel receives the same bytes
		expect(verify(data, "windows-1252", "windows-1252")).toMatchObject({
			...problem,
			severity: "warning"
		});
	});
});

describe("isGuess", () => {
	const invalid = Buffer.concat([encode(code("x"), "ascii"), Buffer.from([0x81, 0x20])]);
	const mixed = Buffer.concat([encode(code("é"), "cp1252"), encode("' là 😊", "utf-8")]);

	test.each([
		["UTF-8 as windows-1252", encode(code("é"), "utf-8"), "windows-1252"],
		["accidental UTF-8", encode(code("模"), "cp936"), "windows-936"],
		["mixed lines as windows-1252", mixed, "windows-1252"],
		["U+FFFD in UTF-8", encode(code("\uFFFD"), "utf-8"), "utf-8"],
		["U+FFFD as windows-1252", encode(code("\uFFFD"), "utf-8"), "windows-1252"],
		["unassigned bytes in the local codepage", invalid, "windows-1252"]
	])("is set if the declared encoding could be right: %s", (_name, data, label) => {
		expect(verify(data, label)?.isGuess).toBe(true);
	});

	test.each([
		["windows-1252 as UTF-8", encode(code("é"), "cp1252"), "utf-8"],
		["mixed lines as UTF-8", mixed, "utf-8"],
		["non-ASCII as ASCII", encode(code("é"), "utf-8"), "ascii"],
		["a BOM", bom(UTF8_BOM, encode(code("é"), "utf-8")), "windows-1252"],
		["UTF-16", Buffer.from(code("é"), "utf16le"), "windows-1252"],
		["bytes that are invalid in the codepage", invalid, "windows-932"],
		["UTF-8 that is invalid in the codepage", encode(code("é日"), "utf-8"), "windows-936"]
	])("is not set if decoding would lose characters: %s", (_name, data, label) => {
		expect(verify(data, label)).toMatchObject({ severity: "error", isGuess: false });
	});
});

describe("warns", () => {
	test.each([
		["windows-1252", "CAFÉ\u00a0!"],
		["windows-874", "แบบ"],
		["windows-932", "ﾃｱ"],
		["windows-936", "模"],
		["windows-949", "표"]
	])("about %s text that is only valid UTF-8 by accident: %s", (label, comment) => {
		expect(verify(encode(code(comment), label), label)).toMatchObject({
			severity: "warning",
			actual: { label: "utf-8", certain: false }
		});
	});

	test("when jschardet strongly suggests another codepage", () => {
		const russian = readFileSync(join(multilingual, "cp1251/src/RussianExample.bas"));
		expect(verify(russian, "windows-1252")).toMatchObject({
			severity: "warning",
			actual: { label: "windows-1251", certain: false }
		});
	});
});
