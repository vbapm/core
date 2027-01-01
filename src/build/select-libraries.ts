import { Manifest } from "../manifest";
import { Reference } from "../manifest/reference";
import { readFile } from "../utils/fs";
import {
	EXCEL_LIBRARIES,
	FORMS_LIBRARY,
	LibraryFile,
	loadLibrary,
	parseLibrary
} from "../vba/libraries";
import { BuildGraph } from "./build-graph";

/** A library that the built project references. */
export interface SelectedLibrary {
	/** Its name in `[references]`. */
	name: string;
	/** The declaration file, or `undefined` if there is none. */
	code?: string;
	/** Path of the declaration file, unless it is one of vbapm. */
	path?: string;
	/** The dependency that the file comes from. */
	dependency?: string;
}

interface Candidate extends LibraryFile {
	/** Its name in `[declarations]`. */
	name: string;
	path: string;
	dependency?: string;
}

export interface SelectedLibraries {
	libraries: SelectedLibrary[];
	/** Declaration files that cannot be read. */
	unreadable: { path: string; dependency?: string }[];
}

/**
 * Find the declaration files of the libraries that the built project references, in the order of the
 * references. A file of the project comes before the ones of its dependencies and of vbapm.
 *
 * Excel adds some libraries by itself, so they are not in the manifest.
 */
export async function selectLibraries(
	graph: BuildGraph,
	project: Manifest,
	dependencies: Manifest[]
): Promise<SelectedLibraries> {
	const own = await readCandidates(project);
	const others = await Promise.all(
		dependencies.map(dependency => readCandidates(dependency, dependency.name))
	);
	const provided = others.flatMap(({ candidates }) => candidates).sort(byNewest);

	const select = (name: string, builtIn: LibraryFile): SelectedLibrary => {
		const isMatch = (candidate: Candidate) => isSame(candidate.guid, builtIn.guid);
		const found = own.candidates.find(isMatch) ?? provided.find(isMatch);
		return found ? toSelected(name, found) : { name, code: builtIn.code };
	};

	const included = EXCEL_LIBRARIES.map(name => ({ name, library: loadLibrary(name) }));
	const forms = loadLibrary(FORMS_LIBRARY);
	const libraries = included.map(({ name, library }) => select(name, library));
	let hasForms = false;
	for (const reference of graph.references) {
		const { name, guid } = reference;
		if (included.some(({ library }) => isSame(library.guid, guid))) continue;
		if (isSame(forms.guid, guid)) {
			hasForms = true;
			libraries.push(select(name, forms));
			continue;
		}
		const isMatch = (candidate: Candidate) => describes(candidate, reference);
		const found = own.candidates.find(isMatch) ?? provided.find(isMatch);
		libraries.push(found ? toSelected(name, found) : { name });
	}
	// A form can also come from a wildcard or a dependency, so the manifest is not enough
	if (!hasForms && graph.components.some(({ type }) => type === "form")) {
		libraries.push(select(FORMS_LIBRARY, forms));
	}
	return { libraries, unreadable: [own, ...others].flatMap(({ unreadable }) => unreadable) };
}

async function readCandidates({ declarations = [] }: Manifest, dependency?: string) {
	const candidates: Candidate[] = [];
	const unreadable: SelectedLibraries["unreadable"] = [];
	for (const { name, path } of declarations) {
		try {
			const code = (await readFile(path)).toString("utf8").replace(/^\uFEFF/, "");
			candidates.push({ ...parseLibrary(code), name, path, dependency });
		} catch {
			unreadable.push({ path, dependency });
		}
	}
	return { candidates, unreadable };
}

/**
 * Whether a file has all that the code can use in a reference. A file for an older version could miss
 * some names, which would be reported by mistake.
 */
function describes(file: Candidate, reference: Reference): boolean {
	// A VBA project has no GUID and no version
	if (reference.peer) return !file.guid && isSame(file.name, reference.name);
	return (
		isSame(file.guid, reference.guid) &&
		file.major === reference.major &&
		file.minor >= reference.minor
	);
}

function isSame(left: string | undefined, right: string | undefined): boolean {
	return !!left && left.toLowerCase() === right?.toLowerCase();
}

function byNewest(left: LibraryFile, right: LibraryFile): number {
	return right.major - left.major || right.minor - left.minor;
}

function toSelected(name: string, { code, path, dependency }: Candidate): SelectedLibrary {
	return { name, code, path, dependency };
}
