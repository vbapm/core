/**
 * End-to-end tests for dependencies from GitHub. They download public repositories.
 */

import { mkdir, readFile, writeFile } from "fs/promises";
import { join } from "path";
import { execute, tmp } from "./__helpers__/execute";

jest.setTimeout(180000);

const DICTIONARY = "757aea9207648821dfc0c382c4a5431836749c3e";
const MANIFEST = `[package]
name = "git-dependency"
version = "0.0.0"
authors = ["Test"]

[source.files]
Main = "src/Main.bas"

[dependencies]
"vba-tools/dictionary" = { git = "https://github.com/VBA-tools/VBA-Dictionary", rev = "${DICTIONARY.slice(0, 7)}" }
filesystem = { git = "https://github.com/vbapm/core", tag = "v0.12.0", directory = "addins/vba-filesystem" }
`;
const CODE = [
	'Attribute VB_Name = "Main"',
	"Sub Run()",
	"Dim Value As New Dictionary",
	'Value.Add "a", FileSystem.JoinPath("a", "b")',
	"End Sub",
	""
].join("\r\n");

test("builds with packages from GitHub", async () => {
	await tmp("git-dependency", async cwd => {
		await mkdir(join(cwd, "src"));
		await writeFile(join(cwd, "src/Main.bas"), CODE);
		await writeFile(join(cwd, "vbaproject.toml"), MANIFEST);

		// Without their code, the checks would report `Dictionary` and `FileSystem`
		const { stdout } = await execute(cwd, "build --target xlsm");
		expect(stdout).toContain("filesystem@0.1.0 git+https://github.com/vbapm/core#tag=v0.12.0&rev=");
		expect(stdout).not.toContain("WARN");

		const lockfile = await readFile(join(cwd, "vbaproject.lock"), "utf8");
		expect(lockfile).toContain(
			`source = "git+https://github.com/VBA-tools/VBA-Dictionary#rev=${DICTIONARY}"`
		);
		expect(lockfile).toMatch(/#tag=v0\.12\.0&rev=[0-9a-f]{40}&directory=addins%2Fvba-filesystem"/);
	});
});
