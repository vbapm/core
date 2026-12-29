import { mkdirSync, writeFileSync } from "fs";
import { mkdtemp, rm } from "fs/promises";
import * as iconv from "iconv-lite";
import { tmpdir } from "os";
import { join } from "path";
import { loadFromProject } from "../../build";
import { env } from "../../env";
import { loadManifest } from "../../manifest";
import { fetchDependencies, loadProject } from "../../project";
import { initProject } from "../init-project";
import { reset, writeFile } from "../../utils/fs";

test("does not add PowerQueries to new project manifests by default", async () => {
	const dir = await mkdtemp(join(tmpdir(), "vbapm-init-power-query-"));
	const writeFileSpy = jest.spyOn({ writeFile }, "writeFile");

	try {
		await initProject({
			name: "power-query-test",
			dir,
			pkg: true,
			git: false,
			configTemplates: false
		});

		const manifestWrite = writeFileSpy.mock.calls.find(([path]) =>
			String(path).endsWith("vbaproject.toml")
		);
		expect(manifestWrite?.[1]).not.toContain("PowerQueries");
		expect(manifestWrite?.[1]).toContain('encoding = "utf-8"');
	} finally {
		writeFileSpy.mockClear();
		await rm(dir, { recursive: true, force: true });
	}
});

describe("with existing source files", () => {
	const { cwd } = env;
	let dir: string;
	beforeEach(async () => {
		dir = await mkdtemp(join(tmpdir(), "vbapm-init-existing-"));
		mkdirSync(join(dir, "src/Modules"), { recursive: true });
		env.cwd = dir;
		env.reporter.silent = true;
	});
	afterEach(async () => {
		env.cwd = cwd;
		env.reporter.silent = false;
		reset();
		await rm(dir, { recursive: true, force: true });
	});

	const add = (name: string, text: string, encoding: string) =>
		writeFileSync(
			join(dir, `src/Modules/${name}.bas`),
			iconv.encode(`Attribute VB_Name = "${name}"\r\n' ${text}\r\n`, encoding)
		);
	const init = async () => {
		await initProject({ name: "x", dir, pkg: true, git: false, configTemplates: false });
		return loadManifest(dir);
	};
	const buildCode = async () => {
		const project = await loadProject();
		const graph = await loadFromProject(project, await fetchDependencies(project));
		return graph.components.map(({ code }) => code).join("");
	};

	test("declares UTF-8 for ASCII files", async () => {
		add("A", "Plain", "utf-8");
		expect((await init()).srcProperties?.encoding).toBe("utf-8");
	});

	test("declares the encoding the files use", async () => {
		add("A", "日本語のコメントです。これはテスト用のモジュールです", "windows-932");
		const manifest = await init();
		expect(manifest.srcProperties).toMatchObject({
			encoding: "windows-932",
			subfolders: { Modules: "Modules" }
		});
		expect(await buildCode()).toContain("日本語");
	});

	test("declares files that differ individually", async () => {
		add("A", "Déjà vu", "utf-8");
		add("B", "日本語のコメントです。これはテスト用のモジュールです", "windows-932");
		const manifest = await init();
		expect(manifest.srcProperties?.encoding).toBe("utf-8");
		expect(manifest.src.find(({ name }) => name === "B")?.encoding).toBe("windows-932");

		const code = await buildCode();
		expect(code).toContain("Déjà vu");
		expect(code).toContain("日本語");
	});

	test("leaves the encoding undeclared if it cannot be determined", async () => {
		// 0x81 and 0xff together are not valid in any of the assumed encodings
		writeFileSync(
			join(dir, "src/Modules/A.bas"),
			Buffer.concat([
				Buffer.from('Attribute VB_Name = "A"\r\n\' '),
				Buffer.from([0x81, 0x20, 0xff, 0x0d, 0x0a])
			])
		);
		const log = jest.spyOn(env.reporter, "log");
		try {
			const manifest = await init();
			expect(manifest.srcProperties?.encoding).toBeUndefined();
			expect(manifest.src).toHaveLength(4);
			expect(log.mock.calls.map(([, message]) => message).join()).toMatch(/A\.bas/);
			await expect(buildCode()).rejects.toThrow("specify the encoding");
		} finally {
			log.mockRestore();
		}
	});
});
