import { readFileSync } from "node:fs";

/** The libraries that have a declaration file in vbapm: the ones that Office adds to a project. */
export const INCLUDED_LIBRARIES = [
	"VBA",
	"Excel",
	"stdole",
	"Office",
	"MSForms",
	"Word",
	"PowerPoint",
	"Access",
	"DAO"
] as const;
type LibraryName = (typeof INCLUDED_LIBRARIES)[number];

/** The libraries that Excel adds to each project, in their order. */
export const EXCEL_LIBRARIES: LibraryName[] = ["VBA", "Excel", "stdole", "Office"];

/** What Excel adds to a project with its first form. */
export const FORMS_LIBRARY: LibraryName = "MSForms";

/**
 * The functions of `VBA` that only exist on a Mac, to add to its file. The names of the parameters of
 * `AppleScriptTask` are not documented, so its flag turns off the checks of its arguments.
 */
export const MAC_FUNCTIONS = `
Module [_MacFunctions]
	Function AppleScriptTask(ScriptFile As String, Handler As String, Parameter As String) As String
	Attribute AppleScriptTask.VB_MemberFlags = "1"
	Function GrantAccessToMultipleFiles(fileArray) As Boolean
End Module
`;

/** A declaration file (`.d.vba`), see docs/design/library-declarations.md. */
export interface LibraryFile {
	code: string;
	/** Nothing for a VBA project. */
	guid?: string;
	major: number;
	minor: number;
}

const loaded = new Map<LibraryName, LibraryFile>();

/** Read a declaration file of vbapm. */
export function loadLibrary(name: LibraryName): LibraryFile {
	let library = loaded.get(name);
	if (!library) {
		// In lib/, the folder is copied next to the bundled files
		const url = new URL(`./libraries/${name}.d.vba`, import.meta.url);
		library = parseLibrary(readFileSync(url, "utf8"));
		loaded.set(name, library);
	}
	return library;
}

/** Read which library a declaration file is for. The checker reads the rest. */
export function parseLibrary(code: string): LibraryFile {
	const attribute = (name: string) =>
		new RegExp(`^[ \\t]*Attribute[ \\t]+${name}[ \\t]*=[ \\t]*"([^"]*)"`, "im").exec(code)?.[1];
	const [major = 0, minor = 0] = (attribute("Lib_Version") ?? "").split(".").map(Number);
	return { code, guid: attribute("Lib_Guid"), major: major || 0, minor: minor || 0 };
}
