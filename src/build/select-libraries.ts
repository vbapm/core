import { EXCEL_LIBRARIES, FORMS_LIBRARY, loadDeclarations } from "../vba/libraries";
import { BuildGraph } from "./build-graph";

/**
 * The declaration files of the libraries that the built project references, in their order, or
 * `undefined` for a library without one.
 *
 * Excel adds some libraries by itself, so they are not in the manifest.
 */
export function selectLibraries(graph: BuildGraph): (string | undefined)[] {
	const included = EXCEL_LIBRARIES.map(loadDeclarations);
	const forms = loadDeclarations(FORMS_LIBRARY);
	const isSame = (left: string, right: string) => left.toLowerCase() === right.toLowerCase();

	const libraries: (string | undefined)[] = included.map(({ code }) => code);
	let hasForms = false;
	for (const { guid } of graph.references) {
		if (included.some(library => isSame(library.guid, guid))) continue;
		const isForms = isSame(forms.guid, guid);
		hasForms ||= isForms;
		libraries.push(isForms ? forms.code : undefined);
	}
	// A form can also come from a wildcard or a dependency, so the manifest is not enough
	if (!hasForms && graph.components.some(({ type }) => type === "form")) {
		libraries.push(forms.code);
	}
	return libraries;
}
