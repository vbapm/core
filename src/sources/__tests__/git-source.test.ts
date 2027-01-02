import { ZipArchive } from "archiver";
import { existsSync, mkdirSync, mkdtempSync, readdirSync, rmSync, writeFileSync } from "fs";
import { dirname } from "path";
import { tmpdir } from "os";
import { jest } from "@jest/globals";
import { GitDependency } from "../../manifest/dependency";
import { join } from "../../utils/path";
import * as git from "../../utils/git";
import { reset } from "../../utils/fs";

const COMMIT = "06b6c45a2e8086a7a761f00bead7460852d6b602";
const OTHER = "1e49ba826b979d1851029dc965ecb6a3ead2a32c";
const URL = "https://github.com/vbapm/declarations";

/** The zip file of each URL. */
const archives = new Map<string, Buffer>();
const download = jest.fn(async (url: string, file: string) => {
	const archive = archives.get(url);
	if (!archive) throw new Error("404 Not Found");
	mkdirSync(dirname(file), { recursive: true });
	writeFileSync(file, archive);
});
await jest.unstable_mockModule("../../utils/download", () => ({ download }));
const { GitSource } = await import("../git-source");

const findCommit = git.findCommit as any as jest.Mock<typeof git.findCommit>;

async function zip(files: Record<string, string>, comment = COMMIT): Promise<Buffer> {
	const archive = new ZipArchive({ comment });
	const chunks: Buffer[] = [];
	archive.on("data", (chunk: Buffer) => chunks.push(chunk));
	for (const [name, content] of Object.entries(files)) {
		archive.append(content, { name: `declarations-${comment}/${name}` });
	}
	await archive.finalize();
	return Buffer.concat(chunks);
}
const manifest = (name: string, rest = "") =>
	`[package]\nname = "${name}"\nversion = "1.2.0"\nauthors = ["A"]\n${rest}`;
const dependency = (value: Partial<GitDependency> = {}): GitDependency => ({
	name: "scripting",
	git: URL,
	tag: "v1",
	directory: "libraries/Scripting",
	...value
});

let cache: string;
beforeEach(async () => {
	cache = mkdtempSync(join(tmpdir(), "vbapm-git-source-"));
	archives.clear();
	archives.set(
		`${URL}/archive/${COMMIT}.zip`,
		await zip({
			"vbaproject.toml": manifest("root"),
			"libraries/Scripting/vbaproject.toml": manifest("scripting"),
			"libraries/Scripting/A.d.vba": "x",
			"libraries/ADODB/vbaproject.toml": manifest("adodb", '[dependencies]\nscripting = "^1"\n'),
			"libraries/Local/vbaproject.toml": manifest(
				"local",
				'[dependencies]\na = { path = "../a" }\n'
			)
		})
	);
	download.mockClear();
	findCommit.mockReset();
	findCommit.mockResolvedValue(COMMIT);
});
afterEach(() => rmSync(cache, { recursive: true, force: true }));

test("resolves a tag to a package at a commit", async () => {
	const source = new GitSource(cache);
	expect(await source.resolve(dependency())).toEqual([
		{
			id: "scripting@1.2.0",
			name: "scripting",
			version: "1.2.0",
			source: `git+${URL}#tag=v1&rev=${COMMIT}&directory=libraries%2FScripting`,
			dependencies: []
		}
	]);
	expect(findCommit).toHaveBeenCalledWith(URL, { tag: "v1" });
});

test("resolves the other kinds of references", async () => {
	const source = new GitSource(cache);
	const resolve = async (value: Partial<GitDependency>) =>
		(await source.resolve({ name: "root", git: `${URL}.git`, ...value }))[0].source;

	expect(await resolve({})).toBe(`git+${URL}#branch=HEAD&rev=${COMMIT}`);
	expect(findCommit).toHaveBeenLastCalledWith(URL, { branch: "HEAD" });
	expect(await resolve({ branch: "a b" })).toBe(`git+${URL}#branch=a%20b&rev=${COMMIT}`);
	expect(findCommit).toHaveBeenCalledTimes(2);

	// A commit is known already. GitHub says what a short one is
	expect(await resolve({ rev: COMMIT })).toBe(`git+${URL}#rev=${COMMIT}`);
	archives.set(`${URL}/archive/06b6c45.zip`, archives.get(`${URL}/archive/${COMMIT}.zip`)!);
	expect(await resolve({ rev: "06b6c45" })).toBe(`git+${URL}#rev=${COMMIT}`);
	expect(findCommit).toHaveBeenCalledTimes(2);
});

test("downloads a repository once for all its packages", async () => {
	const source = new GitSource(cache);
	const [[scripting], [adodb]] = await Promise.all([
		source.resolve(dependency()),
		source.resolve(dependency({ name: "adodb", directory: "libraries/ADODB" }))
	]);
	expect(adodb.dependencies).toEqual([
		{ name: "scripting", version: "^1", registry: "vba-blocks" }
	]);

	const paths = await Promise.all([source.fetch(scripting), new GitSource(cache).fetch(adodb)]);
	const folder = join(cache, `vbapm--declarations-${COMMIT}`);
	expect(paths).toEqual([join(folder, "libraries/Scripting"), join(folder, "libraries/ADODB")]);
	expect(existsSync(join(paths[0], "A.d.vba"))).toBe(true);
	expect(download).toHaveBeenCalledTimes(1);
	expect(readdirSync(cache)).toEqual([`vbapm--declarations-${COMMIT}`]);
});

test("extracts safely when several processes fetch the same repository", async () => {
	const [registration] = await new GitSource(cache).resolve(dependency());
	rmSync(cache, { recursive: true });
	// Each one has its own source
	const paths = await Promise.all([1, 2, 3].map(() => new GitSource(cache).fetch(registration)));
	expect(new Set(paths).size).toBe(1);
	expect(readdirSync(cache)).toEqual([`vbapm--declarations-${COMMIT}`]);
});

test("explains what cannot be found", async () => {
	const source = new GitSource(cache);
	const message = async (value: Partial<GitDependency>) => {
		const error = await source.resolve(dependency(value)).catch((error: Error) => error);
		return (error as Error).message;
	};

	expect(await message({ git: "https://gitlab.com/a/b" })).toMatch(/Only .*github\.com/);
	expect(await message({ git: "git@github.com:a/b" })).toMatch(/Only .*github\.com/);
	expect(await message({ directory: "nope" })).toMatch(/No vbaproject\.toml .*"nope"/);
	expect(await message({ name: "other" })).toMatch(/"scripting", not "other"/);
	expect(await message({ name: "local", directory: "libraries/Local" })).toMatch(/path/);
	expect(await message({ tag: undefined, rev: OTHER })).toMatch(/Failed to download/);

	findCommit.mockResolvedValueOnce(undefined);
	expect(await message({ tag: "v9" })).toMatch(/tag "v9"/);
	findCommit.mockRejectedValueOnce(Object.assign(new Error(), { data: { statusCode: 401 } }));
	expect(await message({})).toMatch(/not found or is private/);
	findCommit.mockRejectedValueOnce(new Error("getaddrinfo ENOTFOUND"));
	expect(await message({})).toMatch(/Failed to reach[^]*ENOTFOUND/);
	expect(readdirSync(cache)).toEqual([`vbapm--declarations-${COMMIT}`]);
});

test("refuses an archive of another commit or with unsafe paths", async () => {
	const source = new GitSource(cache);
	const url = `${URL}/archive/${COMMIT}.zip`;
	archives.set(url, await zip({ "vbaproject.toml": manifest("root") }, OTHER));
	await expect(source.resolve(dependency())).rejects.toThrow(/Failed to download/);

	const archive = await zip({ "vbaproject.toml": manifest("root"), "aa/evil.txt": "x" });
	archives.set(url, Buffer.from(archive.toString("latin1").split("/aa/").join("/../"), "latin1"));
	await expect(source.resolve(dependency())).rejects.toThrow(/Failed to download/);
	expect(readdirSync(cache)).toEqual([]);
});

test("refuses a package with files out of its repository", async () => {
	const url = `${URL}/archive/${COMMIT}.zip`;
	const form = (path: string) => `VERSION 5.00\nOleObjectBlob = "${path}":0000\n`;
	const resolve = async (rest: string, files: Record<string, string> = {}) => {
		reset();
		rmSync(cache, { recursive: true, force: true });
		archives.set(url, await zip({ "packages/a/vbaproject.toml": manifest("a", rest), ...files }));
		const [registration] = await new GitSource(cache).resolve({
			name: "a",
			git: URL,
			directory: "packages/a"
		});
		return registration;
	};

	for (const rest of [
		'[source.files]\nA = "../../../a.bas"',
		'[source.files]\nA = "../../../*.bas"',
		'[source.files]\nA = "..\\\\..\\\\..\\\\a.bas"',
		'[source.files]\nA = { path = "a.frm", binary = "../../../a.frx" }',
		'[declarations]\nA = "../../../a.d.vba"'
	]) {
		await expect(resolve(rest)).rejects.toThrow(/out of its repository/);
	}
	const source = '[source.files]\nA = "a.frm"';
	await expect(resolve(source, { "packages/a/a.frm": form("../../../a.frx") })).rejects.toThrow(
		/out of its repository/
	);

	// A package can use the files of another folder of the repository
	await resolve('[source.files]\nA = "../../shared/a.bas"');
	const locked = await resolve(source, { "packages/a/a.frm": form("../b/a.frx") });

	// A locked package is not resolved again
	writeFileSync(
		join(cache, `vbapm--declarations-${COMMIT}/packages/a/a.frm`),
		form("../../../a.frx")
	);
	reset();
	await expect(new GitSource(cache).fetch(locked)).rejects.toThrow(/out of its repository/);
});
