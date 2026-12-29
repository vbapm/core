import { jest } from "@jest/globals";
import { mkdtemp, realpath, rm, writeFile as writeDiskFile } from "fs/promises";
import { tmpdir } from "os";
import { join } from "path";

// Stand in for Excel: only the workbook export is replaced
await jest.unstable_mockModule("../../addin", () => ({
	createDocument: jest.fn(),
	exportTo: jest.fn(),
	importGraph: jest.fn()
}));
await jest.unstable_mockModule("../../targets/export-target", () => ({
	exportTarget: jest.fn(),
	extractTarget: jest.fn()
}));

await jest.unstable_mockModule("../../targets/build-target", () => ({ buildTarget: jest.fn() }));

const { createDocument, exportTo } = await import("../../addin");
const { buildTarget } = await import("../../targets/build-target");
const { extractTarget } = await import("../../targets/export-target");
const { loadManifest } = await import("../../manifest");
const { copy, reset } = await import("../../utils/fs");
const { initProject } = await import("../init-project");

const originalCwd = process.cwd();
let dir: string;

beforeEach(async () => {
	dir = await realpath(await mkdtemp(join(tmpdir(), "vbapm-init-from-")));
	process.chdir(dir);
	(copy as jest.Mock).mockClear();
});

afterEach(async () => {
	process.chdir(originalCwd);
	reset();
	await rm(dir, { recursive: true, force: true });
});

const options = { pkg: false, git: false, configTemplates: false };

test.each(["relative", "absolute"])("uses a root workbook in place (%s path)", async kind => {
	const filename = "My Book.xlsx";
	await writeDiskFile(join(dir, filename), "workbook");

	await initProject({
		...options,
		dir,
		from: kind === "relative" ? filename : join(dir, filename)
	});

	const manifest = await loadManifest(dir);
	expect(manifest.buildDir).toBe(".");
	expect(manifest.target).toMatchObject({ name: "My Book", type: "xlsx" });
	expect(copy).not.toHaveBeenCalled();
});

test("copies a workbook outside the project root to build/", async () => {
	const project = join(dir, "project");
	await writeDiskFile(join(dir, "Book.xlsx"), "workbook");

	await initProject({ ...options, dir: project, from: "Book.xlsx" });

	expect((await loadManifest(project)).buildDir).toBeUndefined();
	expect(copy).toHaveBeenCalledTimes(1);
	expect((copy as jest.Mock).mock.calls[0][1]).toMatch(/project\/build\/Book\.xlsx$/);
});

test("passes background mode to every Excel operation", async () => {
	await writeDiskFile(join(dir, "Book.xlsx"), "workbook");
	await initProject({ ...options, dir, from: "Book.xlsx", background: true });
	expect((exportTo as jest.Mock).mock.lastCall?.[3]).toEqual({ background: true });

	reset();
	(extractTarget as jest.Mock<() => Promise<string>>).mockResolvedValue(join(dir, "Book.xlsx"));
	await initProject({ ...options, name: "blank", dir, target: "xlam", background: true });
	expect((createDocument as jest.Mock).mock.lastCall?.[2]).toEqual({ background: true });
	expect((buildTarget as jest.Mock).mock.lastCall?.[2]).toEqual({ background: true });
});
