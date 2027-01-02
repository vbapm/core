import { runChecker } from "./checker";

export interface CodeProblem {
	/** Stable name of the kind of problem. */
	kind: string;
	message: string;
	/** Line in the code, starting at 1. */
	line: number;
	/** Column in UTF-16 units, starting at 1. */
	column: number;
}

/** The numbers are the ones of the checker. */
export enum ModuleKind {
	Standard = 0,
	Class = 1,
	Document = 2,
	Form = 3
}

export interface ProjectFile {
	name: string;
	kind: ModuleKind;
	code: string;
}

export interface ProjectToCheck {
	files: ProjectFile[];
	/**
	 * The declaration files of the libraries that the project references, in their order, or
	 * `undefined` for a library without one. What is not declared can come from that library, so it
	 * is not reported.
	 */
	libraries: (string | undefined)[];
	/** The name of the VBA project, if it is known. */
	projectName?: string;
	/** Whether the files have all the modules of the project, also the documents and the forms. */
	hasAllModules: boolean;
	/** Whether the code runs on a Mac, which decides the active branches of `#If`. */
	isMac?: boolean;
}

export interface ProjectProblems {
	/** The problems of each file. */
	files: CodeProblem[][];
	/** The problems of each declaration file. One with a problem is not used for the checks. */
	libraries: CodeProblem[][];
}

/**
 * Find the syntax errors and the other compile errors in the code of a project.
 *
 * @throws If the checker cannot be loaded or fails.
 */
export function checkProject(project: ProjectToCheck): ProjectProblems {
	const input: Uint8Array[] = [];
	const encoder = new TextEncoder();
	const number = (value: number) => {
		const bytes = new Uint8Array(4);
		new DataView(bytes.buffer).setUint32(0, value, true);
		input.push(bytes);
	};
	const text = (value: string) => {
		const bytes = encoder.encode(value);
		number(bytes.length);
		input.push(bytes);
	};

	number(project.isMac ? 1 : 0);
	number(project.hasAllModules ? 1 : 0);
	text(project.projectName ?? "");
	number(project.libraries.length);
	for (const library of project.libraries) text(library ?? "");
	number(project.files.length);
	for (const file of project.files) {
		number(file.kind);
		text(file.name);
		text(file.code);
	}
	return runChecker(Buffer.concat(input)) as ProjectProblems;
}
