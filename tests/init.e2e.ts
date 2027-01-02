/**
 * End-to-end tests for `vba init`.
 */

import { ensureDir, readFile, writeFile } from "fs-extra";
import { join } from "path";
import { standard } from "./__fixtures__";
import { execute, setup, tmp } from "./__helpers__/execute";

jest.setTimeout(180000);

describe("init", () => {
	test("init and new --from record the VBA project name so a rebuild keeps it", async () => {
		await setup(standard, "init-codename-build", async built => {
			const codename = 'codename = "MyProject"';
			const manifestPath = join(built, "vbaproject.toml");
			const manifest = await readFile(manifestPath, "utf-8");
			await writeFile(manifestPath, manifest.replace("[project]\n", `[project]\n${codename}\n`));
			await execute(built, "build");

			await tmp("init-codename", async cwd => {
				const project = join(cwd, "from-init");
				await ensureDir(project);
				await execute(project, `init --from ${join(built, "build/standard.xlsm")} --no-git`);
				expect(await readFile(join(project, "vbaproject.toml"), "utf-8")).toContain(codename);

				// Rebuild from source, then read the name from the new workbook
				await execute(project, "build");
				await execute(cwd, `new from-new --from ${join(project, "build/standard.xlsm")} --no-git`);
				expect(await readFile(join(cwd, "from-new/vbaproject.toml"), "utf-8")).toContain(codename);
			});
		});
	});
});
