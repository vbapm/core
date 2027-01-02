import { ensureDir, remove, writeFile } from "fs-extra";
import { tmpFolder } from "../../utils/fs";
import { join } from "../../utils/path";
import { Target } from "../../manifest/target";
import { readWorkbookCodeName } from "../read-document-modules";

let dir: string;
const target = (): Target => ({ name: "book", type: "xlsm", path: dir, filename: "book.xlsm" });

beforeEach(async () => {
	dir = await tmpFolder();
});

afterEach(async () => {
	await remove(dir);
});

async function writeWorkbook(properties: string): Promise<void> {
	await ensureDir(join(dir, "xl"));
	await writeFile(join(dir, "xl", "workbook.xml"), `<workbook>${properties}<sheets/></workbook>`);
}

test("reads the declared code name", async () => {
	await writeWorkbook('<workbookPr codeName="MyProjectWB"/>');
	expect(await readWorkbookCodeName(target())).toBe("MyProjectWB");
});

test("returns undefined when no code name is declared", async () => {
	await writeWorkbook("<workbookPr/>");
	expect(await readWorkbookCodeName(target())).toBeUndefined();

	await writeWorkbook("");
	expect(await readWorkbookCodeName(target())).toBeUndefined();
});

test("returns undefined when the target has no workbook.xml", async () => {
	expect(await readWorkbookCodeName(target())).toBeUndefined();
});
