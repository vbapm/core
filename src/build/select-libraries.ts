import { Manifest } from "../manifest";
import { Reference } from "../manifest/reference";
import { readFile } from "../utils/fs";
import {
	EXCEL_LIBRARIES,
	FORMS_LIBRARY,
	INCLUDED_LIBRARIES,
	LibraryFile,
	loadLibrary,
	MAC_FUNCTIONS,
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
 * Excel adds some libraries by itself, so they are not in the manifest. On a Mac, the files for Windows
 * are used too, since there are no others.
 */
export async function selectLibraries(
	graph: BuildGraph,
	project: Manifest,
	dependencies: Manifest[],
	isMac = false
): Promise<SelectedLibraries> {
	const own = await readCandidates(project);
	const others = await Promise.all(
		dependencies.map(dependency => readCandidates(dependency, dependency.name))
	);
	const provided = others.flatMap(({ candidates }) => candidates).sort(byNewest);

	const select = (reference: Reference): SelectedLibrary => {
		const { name } = reference;
		const isMatch = (file: Candidate) => describes(file, file.name, reference);
		const found = own.candidates.find(isMatch) ?? provided.find(isMatch);
		if (found) return { name, code: found.code, path: found.path, dependency: found.dependency };
		const included = INCLUDED_LIBRARIES.find(other =>
			describes(loadLibrary(other), other, reference)
		);
		if (!included) return { name };
		const { code } = loadLibrary(included);
		return { name, code: isMac && included === "VBA" ? code + MAC_FUNCTIONS : code };
	};

	const references = EXCEL_LIBRARIES.map(toReference);
	const add = (reference: Reference) => {
		const isKnown = references.some(({ guid }) => isSame(guid, reference.guid));
		if (!isKnown) references.push(reference);
	};
	graph.references.forEach(add);
	// A form can also come from a wildcard or a dependency, so the manifest is not enough
	if (graph.components.some(({ type }) => type === "form")) add(toReference(FORMS_LIBRARY));

	return {
		libraries: references.map(select),
		unreadable: [own, ...others].flatMap(({ unreadable }) => unreadable)
	};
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
function describes(file: LibraryFile, name: string, reference: Reference): boolean {
	// A VBA project has no GUID and no version
	if (reference.peer) return !file.guid && isSame(name, reference.name);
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

/** A reference that Excel adds by itself. */
function toReference(name: (typeof INCLUDED_LIBRARIES)[number]): Reference {
	const { guid = "", major, minor } = loadLibrary(name);
	return { name, guid, major, minor };
}
