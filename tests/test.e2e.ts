/**
 * End-to-end tests for `vba test`.
 */

import { ensureDir, readFile, writeFile } from "fs-extra";
import { join } from "path";
import { execute, tmp } from "./__helpers__/execute";

// Records which kind of Excel instance ran the tests
const testsModule = [
	'Attribute VB_Name = "Tests"',
	"Public Function Run(Output As String, Name As String) As String",
	"    Dim File As Integer",
	"    File = FreeFile",
	'    Open ThisWorkbook.Path & "\\result.txt" For Output As #File',
	'    Print #File, Name & " visible=" & CStr(CLng(Application.Visible))',
	"    Close #File",
	"End Function",
	""
].join("\r\n");

jest.setTimeout(180000);

// Background mode is Windows-only
const windowsTest = process.platform === "win32" ? test : test.skip;

describe("test", () => {
	windowsTest("runs tests in a hidden Excel instance with --background", async () => {
		await tmp("test-background", async cwd => {
			await execute(cwd, "new test-background.xlsm --no-git --background");

			const dir = join(cwd, "test-background");
			await ensureDir(join(dir, "src", "Modules"));
			await writeFile(join(dir, "src", "Modules", "Tests.bas"), testsModule);
			await execute(dir, "build --background");
			await execute(dir, "test example --background");

			const result = await readFile(join(dir, "build", "result.txt"), "utf8");
			expect(result.trim()).toBe("example visible=0");
		});
	});
});
