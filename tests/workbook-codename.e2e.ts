/**
 * End-to-end tests for a workbook whose code name isn't `ThisWorkbook`.
 *
 * The workbook module must be built into the workbook document module, not as a
 * class module, so that its event handlers run
 * (https://github.com/vbapm/core/issues/169).
 */

import { move, readdir, readFile, writeFile } from "fs-extra";
import { join } from "path";
import { withDrawing } from "./__fixtures__";
import { closePersistentSession, execute, run, setup } from "./__helpers__/execute";

jest.setTimeout(180000);

afterAll(async () => {
	await closePersistentSession();
});

const PROBE = [
	'Attribute VB_Name = "Probe"',
	"Public Handled As Boolean",
	"",
	"Public Function Inspect() As String",
	"    Dim Component As Object",
	"    Dim Details As String",
	"    For Each Component In ThisWorkbook.VBProject.VBComponents",
	'        Details = Details & Component.Name & ":" & Component.Type & ";"',
	"    Next Component",
	"",
	"    ' Events are disabled when running macros, so Workbook_Open can't be used here",
	"    Application.EnableEvents = True",
	'    Sheet1.Range("A1").Value = 1',
	"    Application.EnableEvents = False",
	"",
	'    Inspect = "{""success"":true,""messages"":[""" & Details & """,""handled:" & Handled & """],""warnings"":[],""errors"":[]}"',
	"End Function",
	""
].join("\r\n");

const EVENT_HANDLER = [
	"Private Sub Workbook_SheetChange(ByVal Sh As Object, ByVal Target As Range)",
	"    Probe.Handled = True",
	"End Sub",
	""
].join("\r\n");

/** Rename the workbook module of the fixture, as `vba extract` would write it. */
async function renameWorkbook(cwd: string, codeName: string): Promise<void> {
	const source = join(cwd, "src", "ThisWorkbook.cls");
	const code = (await readFile(source, "utf8")).replace(
		'VB_Name = "ThisWorkbook"',
		`VB_Name = "${codeName}"`
	);
	await writeFile(source, `${code.trimEnd()}\r\n\r\n${EVENT_HANDLER}`);
	if (codeName !== "ThisWorkbook") await move(source, join(cwd, "src", `${codeName}.cls`));
	await writeFile(join(cwd, "src", "Probe.bas"), PROBE);

	const manifest = join(cwd, "vbaproject.toml");
	await writeFile(
		manifest,
		(await readFile(manifest, "utf8")).replace(
			'ThisWorkbook = "src/ThisWorkbook.cls"',
			`${codeName} = "src/${codeName}.cls"\nProbe = "src/Probe.bas"`
		)
	);

	await declareCodeName(cwd, codeName);
}

/** Set the code name declared by the target. */
async function declareCodeName(cwd: string, codeName: string): Promise<void> {
	const workbook = join(cwd, "targets", "xlsm", "xl", "workbook.xml");
	await writeFile(
		workbook,
		(await readFile(workbook, "utf8")).replace(
			'<workbookPr codeName="ThisWorkbook"',
			`<workbookPr codeName="${codeName}"`
		)
	);
}

describe("workbook with a custom code name", () => {
	test("builds the workbook module into the workbook document module", async () => {
		await setup(withDrawing, "workbook-codename", async cwd => {
			await renameWorkbook(cwd, "MyProjectWB");
			await execute(cwd, "build");

			const result = await run("excel", join(cwd, "build", "with-drawing.xlsm"), "Probe.Inspect");

			// 100 is vbext_ct_Document and 1 is vbext_ct_StdModule
			expect(result.messages).toEqual(["MyProjectWB:100;Sheet1:100;Probe:1;", "handled:True"]);
		});
	});

	test("keeps the default name when the source of the workbook module uses it", async () => {
		await setup(withDrawing, "workbook-codename-default", async cwd => {
			await renameWorkbook(cwd, "ThisWorkbook");
			await declareCodeName(cwd, "MyProjectWB");
			await execute(cwd, "build");

			const result = await run("excel", join(cwd, "build", "with-drawing.xlsm"), "Probe.Inspect");

			expect(result.messages).toEqual(["ThisWorkbook:100;Sheet1:100;Probe:1;", "handled:True"]);
		});
	});

	test("keeps the default name when a standard module uses the declared one", async () => {
		await setup(withDrawing, "workbook-codename-module", async cwd => {
			await renameWorkbook(cwd, "ThisWorkbook");
			await declareCodeName(cwd, "MyProjectWB");
			await writeFile(
				join(cwd, "src", "MyProjectWB.bas"),
				'Attribute VB_Name = "MyProjectWB"\r\nPublic Sub Unrelated()\r\nEnd Sub\r\n'
			);
			const manifest = join(cwd, "vbaproject.toml");
			await writeFile(
				manifest,
				(await readFile(manifest, "utf8")).replace(
					'Probe = "src/Probe.bas"',
					'Probe = "src/Probe.bas"\nMyProjectWB = "src/MyProjectWB.bas"'
				)
			);
			await execute(cwd, "build");

			const result = await run("excel", join(cwd, "build", "with-drawing.xlsm"), "Probe.Inspect");

			const [components, handled] = result.messages;
			expect(components.split(";").filter(Boolean).sort()).toEqual([
				"MyProjectWB:1",
				"Probe:1",
				"Sheet1:100",
				"ThisWorkbook:100"
			]);
			expect(handled).toBe("handled:True");
		});
	});

	test("keeps the workbook module through a build and extract round-trip", async () => {
		await setup(withDrawing, "workbook-codename-extract", async cwd => {
			await renameWorkbook(cwd, "MyProjectWB");
			await execute(cwd, "build");
			await execute(cwd, "extract --target xlsm");

			expect((await readdir(join(cwd, "src"))).sort()).toEqual([
				"MyProjectWB.cls",
				"Probe.bas",
				"Sheet1.cls"
			]);
			const workbook = await readFile(join(cwd, "targets", "xlsm", "xl", "workbook.xml"), "utf8");
			expect(workbook).toContain('codeName="MyProjectWB"');
		});
	});
});
