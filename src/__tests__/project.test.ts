import { mkdirSync, mkdtempSync, rmSync, writeFileSync } from "fs";
import { tmpdir } from "os";
import { env } from "../env";
import { Message } from "../messages";
import { fetchDependencies, loadProject } from "../project";
import { join } from "../utils/path";

describe("codename in [package]", () => {
	const reporter = env.reporter;
	let root: string;
	let messages: [string, string][];

	beforeEach(() => {
		root = mkdtempSync(join(tmpdir(), "vbapm-project-"));
		messages = [];
		env.reporter = {
			...reporter,
			silent: true,
			log: (id: string, message: string) => void messages.push([id, message])
		} as typeof reporter;
	});
	afterEach(() => {
		env.reporter = reporter;
		rmSync(root, { recursive: true, force: true });
	});

	const warnings = () => messages.filter(([id]) => id === Message.CodenameIgnored);

	const PACKAGE = '[package]\nname = "lib"\nversion = "1.0.0"\nauthors = ["A"]\n';
	const CODENAME = 'codename = "MyLib"\n';

	function write(dir: string, manifest: string): string {
		const path = join(root, dir);
		mkdirSync(path);
		writeFileSync(join(path, "vbaproject.toml"), manifest);
		return path;
	}

	test("warns that it is ignored", async () => {
		await loadProject(write("lib", PACKAGE + CODENAME));

		expect(warnings()).toHaveLength(1);
		expect(warnings()[0][1]).toContain('"codename" is ignored in [package]');
	});

	test("does not warn for a package without one", async () => {
		await loadProject(write("lib", PACKAGE));
		expect(warnings()).toEqual([]);
	});

	test("does not warn for a project, nor for the packages it depends on", async () => {
		write("lib", PACKAGE + CODENAME);
		const project = await loadProject(
			write(
				"app",
				`[project]\nname = "app"\ntarget = "xlsm"\n${CODENAME}\n[dependencies]\nlib = { path = "../lib" }\n`
			)
		);
		const dependencies = await fetchDependencies(project);

		expect(dependencies.map(({ name }) => name)).toEqual(["lib"]);
		expect(warnings()).toEqual([]);
	});
});
