/**
 * End-to-end tests for `vba declare`. They read a library of Windows, and don't need Excel.
 */

import { readFile, writeFile } from "fs/promises";
import { join } from "path";
import { execute, tmp } from "./__helpers__/execute";

jest.setTimeout(180000);

const MANIFEST = `[project]
name = "declare"
target = "xlsm"

[references]
Scripting = { version = "1.0", guid = "{420B2830-E718-11CF-893D-00A0C9054228}" }
`;

describe("declare", () => {
	test("describes a library that is installed", async () => {
		await tmp("declare", async cwd => {
			await writeFile(join(cwd, "vbaproject.toml"), MANIFEST);
			const { stdout } = await execute(cwd, "declare");
			expect(stdout).toContain("Described Scripting in declarations/Scripting.d.vba");

			const code = await readFile(join(cwd, "declarations/Scripting.d.vba"), "utf8");
			expect(code).toContain("\nClass FileSystemObject\n\tAttribute VB_Creatable = True\n");
			expect(await readFile(join(cwd, "vbaproject.toml"), "utf8")).toBe(
				`${MANIFEST}\n[declarations]\nScripting = "declarations/Scripting.d.vba"\n`
			);
		});
	});
});
