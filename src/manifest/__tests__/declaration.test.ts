import { mkdtemp, rm, writeFile } from "fs/promises";
import { tmpdir } from "os";
import { readFile, reset } from "../../utils/fs";
import { join } from "../../utils/path";
import { formatManifest, loadManifest, parseManifest, writeManifest } from "../index";

const BASE = { project: { name: "a", target: "xlsm" } };

test("parses and formats [declarations]", () => {
	const value = { ...BASE, declarations: { Scripting: "declarations/Scripting.d.vba" } };
	const manifest = parseManifest(value, "/project");
	expect(manifest.declarations).toEqual([
		{ name: "Scripting", path: join("/project", "declarations/Scripting.d.vba") }
	]);
	expect(formatManifest(manifest, "/project")).toMatchObject({ declarations: value.declarations });
	expect(parseManifest(BASE, "/project").declarations).toBeUndefined();
});

test("throws for invalid declarations", () => {
	for (const declarations of ["A.d.vba", { A: "A.bas" }, { A: { path: "A.d.vba" } }]) {
		expect(() => parseManifest({ ...BASE, declarations }, "/project")).toThrow(/[Dd]eclaration/);
	}
});

test("keeps [declarations] when the manifest is written", async () => {
	const dir = await mkdtemp(join(tmpdir(), "vbapm-manifest-"));
	try {
		const path = join(dir, "vbaproject.toml");
		const section = '[declarations]\n# For the checks\nScripting = "Scripting.d.vba"\n';
		await writeFile(path, `[project]\nname = "a"\ntarget = "xlsm"\n\n${section}`);
		const manifest = await loadManifest(dir);
		manifest.src.push({ name: "A", path: join(dir, "src/A.bas") });
		await writeManifest(manifest, dir);
		const toml = String(await readFile(path));
		expect(toml).toContain(section);
		expect(toml).toContain('A = "src/A.bas"');
	} finally {
		reset();
		await rm(dir, { recursive: true, force: true });
	}
});
