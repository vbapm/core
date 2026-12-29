import { mkdir, mkdtemp, rm, writeFile as writeDiskFile } from "fs/promises";
import * as iconv from "iconv-lite";
import { tmpdir } from "os";
import { join } from "../../utils/path";
import { ENCODING_CHECK_GUIDE } from "../../build/report-encoding-problems";
import { env } from "../../env";
import { loadManifest } from "../../manifest";
import { reset, readFile } from "../../utils/fs";
import { addSource } from "../add-source";

afterEach(reset);

test("creates and registers a Power Query source file", async () => {
	const dir = await mkdtemp(join(tmpdir(), "vbapm-add-power-query-"));
	await writeDiskFile(
		join(dir, "vbaproject.toml"),
		'[project]\nname = "add-power-query-test"\ntarget = "xlsm"\n',
		"utf8"
	);

	try {
		const result = await addSource({ name: "New Query.pq", dir, dev: false });
		const expectedPath = join(dir, "src", "New Query.pq");

		expect(result).toEqual({ path: expectedPath, isNew: true });
		expect(await readFile(expectedPath, "utf8")).toBe("let\n    Source = null\nin\n    Source\n");
		expect((await loadManifest(dir)).src).toEqual([{ name: "New Query", path: expectedPath }]);
	} finally {
		await rm(dir, { recursive: true, force: true });
	}
});

describe("with an existing file", () => {
	let dir: string;
	beforeEach(async () => {
		dir = await mkdtemp(join(tmpdir(), "vbapm-add-existing-"));
		await mkdir(join(dir, "src"));
	});
	afterEach(() => rm(dir, { recursive: true, force: true }));

	const add = async (declared: string | undefined, data: Uint8Array, files = "") => {
		const source = declared ? `\n[source]\nencoding = "${declared}"\n` : "";
		await writeDiskFile(
			join(dir, "vbaproject.toml"),
			`[project]\nname = "x"\ntarget = "xlsm"\n${source}${files}`
		);
		await writeDiskFile(join(dir, "src/A.bas"), data);
		return addSource({ name: "A", dir, dev: false });
	};
	const code = (comment: string, encoding: string) =>
		iconv.encode(`Attribute VB_Name = "A"\r\n' ${comment}\r\n`, encoding);
	const entry = async () => (await loadManifest(dir)).src[0];

	test.each([
		["it matches the declared one", "utf-8", "utf-8"],
		["none is declared", undefined, "cp1252"]
	])("does not declare its encoding if %s", async (_name, declared, encoding) => {
		expect(await add(declared, code("Déjà vu", encoding))).not.toHaveProperty("encoding");
		expect(await entry()).toEqual({ name: "A", path: join(dir, "src/A.bas") });
	});

	test("declares its encoding if it differs", async () => {
		const japanese = "日本語のコメントです。これはテスト用のモジュールです";
		const result = await add("utf-8", code(japanese, "cp932"));
		expect(result).toMatchObject({ isNew: false, encoding: "windows-932" });
		expect((await entry()).encoding).toBe("windows-932");
	});

	test.each([
		["accepts valid content", "cp1252", code("é", "utf-8"), undefined],
		["declares the encoding of invalid content", "utf-8", code("é", "cp1252"), "windows-1252"]
	])("%s with verify-encoding = false on a wildcard", async (_name, declared, data, encoding) => {
		const files = '\n[source.files]\nModules = { path = "src/*.bas", verify-encoding = false }\n';
		expect((await add(declared, data, files)).encoding).toBe(encoding);
	});

	test("mentions verify-encoding if it could hide the problem", async () => {
		const log = jest.spyOn(env.reporter, "log");
		await add("cp936", code("模", "cp936"));
		expect(log.mock.calls.map(([, message]) => message).join("\n")).toContain(
			'If the file is correct, add "verify-encoding = false" to its entry in vbaproject.toml.'
		);
		log.mockRestore();
	});

	test.each([
		["cp1252", `see:\n${ENCODING_CHECK_GUIDE}`],
		["utf-8", /The file was not added to vbaproject\.toml\.$/]
	])("only links to the guide if it could hide the error: %s", async (declared, expected) => {
		const data = Buffer.concat([code("Déjà", "cp1252"), code("vu là-bas 😊", "utf-8")]);
		await expect(add(declared, data)).rejects.toThrow(expected);
	});

	test("does not add a UTF-16 file without a BOM", async () => {
		await expect(add("utf-8", code("é", "utf-16le"))).rejects.toThrow("byte order mark (BOM)");
		expect(await entry()).toBeUndefined();
	});

	test("does not add a file whose encoding cannot be determined", async () => {
		const data = Buffer.concat([code("Déjà", "cp1252"), code("vu là-bas 😊", "utf-8")]);
		await expect(add("utf-8", data)).rejects.toThrow("The file was not added");
		expect(await entry()).toBeUndefined();
	});
});
