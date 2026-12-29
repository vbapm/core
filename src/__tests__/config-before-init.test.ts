import { mkdtemp, rm, writeFile } from "fs/promises";
import { tmpdir } from "os";
import { join } from "path";
import { resolveBackgroundMode } from "../config";
import { env } from "../env";

test("reads local settings from a directory without a project", async () => {
	const root = await mkdtemp(join(tmpdir(), "vbapm-config-before-init-"));
	const { bin, cwd } = env;

	try {
		env.bin = join(root, "bin");
		env.cwd = root;
		expect(await resolveBackgroundMode()).toBe(false);

		await writeFile(join(root, "vbapm.toml"), "background = true\n");
		expect(await resolveBackgroundMode()).toBe(true);
	} finally {
		env.bin = bin;
		env.cwd = cwd;
		await rm(root, { recursive: true, force: true });
	}
});
