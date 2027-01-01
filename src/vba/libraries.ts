import { readFileSync } from "node:fs";

/** The libraries that have a declaration file in vbapm. */
type LibraryName = "VBA" | "Excel" | "stdole" | "Office" | "MSForms";

/** The libraries that Excel adds to each project, in their order. */
export const EXCEL_LIBRARIES: LibraryName[] = ["VBA", "Excel", "stdole", "Office"];

/** What Excel adds to a project with its first form. */
export const FORMS_LIBRARY: LibraryName = "MSForms";

/** A declaration file (`.d.vba`), see docs/design/library-declarations.md. */
export interface Declarations {
	guid: string;
	code: string;
}

const loaded = new Map<LibraryName, Declarations>();

/** Read a declaration file of vbapm. */
export function loadDeclarations(name: LibraryName): Declarations {
	let declarations = loaded.get(name);
	if (!declarations) {
		// In lib/, the folder is copied next to the bundled files
		const code = readFileSync(new URL(`./libraries/${name}.d.vba`, import.meta.url), "utf8");
		const guid = /^Attribute Lib_Guid = "(.+)"/m.exec(code)?.[1] ?? "";
		declarations = { guid, code };
		loaded.set(name, declarations);
	}
	return declarations;
}
