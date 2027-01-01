import { yellowBright } from "@timhall/ansi-colors";
import { env } from "../env";
import { Target } from "../manifest/target";
import { Message } from "../messages";
import { Project } from "../project";
import { readDocumentModules } from "./read-document-modules";
import { relative } from "../utils/path";
import {
	checkProject,
	CodeProblem,
	ModuleKind,
	ProjectFile,
	ProjectToCheck
} from "../vba/check-project";
import { BuildGraph } from "./build-graph";
import { Component } from "./component";
import { selectLibraries } from "./select-libraries";

const debug = env.debug("vbapm:check");

const MAX_LISTED_PROBLEMS = 20;

export interface CheckOptions {
	check?: typeof checkProject;
	isMac?: boolean;
}

/**
 * Show a warning for the code that VBA cannot compile. It never stops the build, and neither does a
 * failure of the check itself.
 *
 * @param target - Target with the workbook that receives the code, or `undefined` for a new one.
 */
export async function reportCodeProblems(
	project: Project,
	graph: BuildGraph,
	target: Target | undefined,
	options: CheckOptions = {}
): Promise<void> {
	const { check = checkProject, isMac = process.platform === "darwin" } = options;
	const start = performance.now();
	const { components } = graph;

	let found: (CodeProblem[] | undefined)[];
	try {
		const documents = target && (await readDocumentModules(target));
		const files = toFiles(components, documents);
		try {
			found = check({
				files: [...files, ...emptyDocuments(files, documents)],
				// The libraries of Office are not the same on a Mac
				libraries: isMac ? [undefined] : selectLibraries(graph),
				projectName: graph.name,
				hasAllModules: documents !== undefined,
				isMac
			}).files;
		} catch (error) {
			debug("failed to check the project", error);
			found = files.map(file => checkAlone(file, check, isMac));
		}
	} catch (error) {
		debug("failed to prepare the check", error);
		found = components.map(() => undefined);
	}
	debug(`${components.length} components in ${(performance.now() - start).toFixed(1)} ms`);

	const problems: string[] = [];
	const unchecked: string[] = [];
	components.forEach((component, index) => {
		const path = component.details.path;
		const file = path ? relative(project.paths.dir, path).replace(/\\/g, "/") : component.filename;
		const dependency = graph.fromDependencies.components.get(component);
		const owner = dependency ? ` (from "${dependency}")` : "";
		const own = found[index];
		if (!own) unchecked.push(`  ${file}`);
		for (const { column, line, message } of own ?? []) {
			problems.push(`  ${file}:${line}:${column}${owner}: ${message}`);
		}
	});
	if (problems.length > 0) {
		warn(Message.CodeProblems, "VBA cannot compile the code of these source files:", problems);
	}
	if (unchecked.length > 0) {
		warn(Message.CodeUnchecked, "The code of these files could not be checked:", unchecked);
	}
}

/** The names of modules ignore case. */
const key = (name: string) => name.toLowerCase();

function toFiles(components: Component[], documents: string[] | undefined): ProjectFile[] {
	const documentNames = documents && new Set(documents.map(key));
	return components.map(component => ({
		name: component.name,
		kind: moduleKind(component, components, documentNames),
		code: component.code
	}));
}

/** The workbook and its sheets have a module, even if the project has no file for it. */
function emptyDocuments(files: ProjectFile[], documents: string[] = []): ProjectFile[] {
	const names = new Set(files.map(({ name }) => key(name)));
	return documents
		.filter(name => !names.has(key(name)))
		.map(name => ({ name, kind: ModuleKind.Document, code: "" }));
}

function moduleKind(
	component: Component,
	components: Component[],
	documentNames: Set<string> | undefined
): ModuleKind {
	switch (component.type) {
		case "module":
			return ModuleKind.Standard;
		case "form":
			return ModuleKind.Form;
		case "object":
			return ModuleKind.Document;
	}
	if (documentNames) {
		return documentNames.has(key(component.name)) ? ModuleKind.Document : ModuleKind.Class;
	}
	// The files of a class and of a document have the same extension. A document always has these two
	// attributes, and `New` cannot create another one
	const isDocument =
		/^Attribute VB_PredeclaredId = True/m.test(component.code) &&
		/^Attribute VB_Exposed = True/m.test(component.code) &&
		!components.some(({ code }) => creates(code, component.name));
	return isDocument ? ModuleKind.Document : ModuleKind.Class;
}

function creates(code: string, name: string): boolean {
	return code.toLowerCase().includes(`new ${key(name)}`);
}

/** What can be found in a file without the rest of the project. */
function checkAlone(
	file: ProjectFile,
	check: (project: ProjectToCheck) => { files: CodeProblem[][] },
	isMac: boolean
): CodeProblem[] | undefined {
	try {
		return check({ files: [file], libraries: [undefined], hasAllModules: false, isMac }).files[0];
	} catch (error) {
		debug(`failed to check ${file.name}`, error);
		return undefined;
	}
}

function warn(message: Message, intro: string, lines: string[]): void {
	const listed = lines.slice(0, MAX_LISTED_PROBLEMS);
	const rest = lines.length - listed.length;
	if (rest > 0) listed.push(`  and ${rest} more`);
	env.reporter.log(message, yellowBright(`WARN: ${intro}\n\n${listed.join("\n")}\n`));
}
