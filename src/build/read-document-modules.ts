import { Target } from "../manifest/target";
import { pathExists, readFile } from "../utils/fs";
import { join } from "../utils/path";
import { readdir } from "fs/promises";

const SHEET_FOLDERS = ["worksheets", "chartsheets", "dialogsheets", "macrosheets"];

/**
 * The names of the modules that Excel has for the workbook of a target and for its sheets, or
 * `undefined` if one of them is not in the files.
 *
 * Excel only saves the names after the project has been opened in the VBA editor. It then chooses the
 * missing ones in the language of Office.
 */
export async function readDocumentModules(target: Target): Promise<string[] | undefined> {
	const folder = join(target.path, "xl");
	// The modules of an existing VBA project are not known
	if (await pathExists(join(folder, "vbaProject.bin"))) return;

	const workbook = join(folder, "workbook.xml");
	if (!(await pathExists(workbook))) return;
	const names = [await readCodeName(workbook, "workbookPr")];

	for (const name of SHEET_FOLDERS) {
		const sheets = join(folder, name);
		if (!(await pathExists(sheets))) continue;
		for (const file of await readdir(sheets)) {
			if (file.endsWith(".xml")) names.push(await readCodeName(join(sheets, file), "sheetPr"));
		}
	}
	return names.every(name => name !== undefined) ? names : undefined;
}

async function readCodeName(path: string, element: string): Promise<string | undefined> {
	const xml = (await readFile(path)).toString("utf8");
	return new RegExp(`<${element}\\s[^>]*?\\bcodeName="([^"]+)"`).exec(xml)?.[1];
}
