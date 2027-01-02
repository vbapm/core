import { yellowBright } from "@timhall/ansi-colors";
import { env } from "../env";
import { Manifest } from "../manifest";
import { Target } from "../manifest/target";
import { Message } from "../messages";
import { Project } from "../project";
import { readDocumentModules } from "./read-document-modules";
import { join, relative } from "../utils/path";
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

const DECLARATIONS_URL = "https://github.com/vbapm/core/blob/main/docs/guides/declarations.md";

const MAX_LISTED_PROBLEMS = 20;

export interface CheckOptions {
	check?: typeof checkProject;
	isMac?: boolean;
}

export interface CheckResult {
	/** Whether all the files could be checked and have no problem. */
	isValid: boolean;
	/** Whether the files could be checked together. Otherwise, some problems may not be found. */
	isComplete: boolean;
}

/**
 * Show a warning for the code that VBA cannot compile. It never stops the build, and neither does a
 * failure of the check itself.
 *
 * @param dependencies - All the dependencies, also the ones that are not in the build, since they can
 *   describe a library.
 * @param target - Target with the workbook that receives the code, or `undefined` for a new one.
 */
export async function reportCodeProblems(
	project: Project,
	dependencies: Manifest[],
	graph: BuildGraph,
	target: Target | undefined,
	options: CheckOptions = {}
): Promise<CheckResult> {
	const { check = checkProject, isMac = process.platform === "darwin" } = options;
	const start = performance.now();
	const { components } = graph;

	const describe = (path: string, dependency?: string) => {
		const file = relative(project.paths.dir, path).replace(/\\/g, "/");
		return { file, owner: dependency ? ` (from "${dependency}")` : "" };
	};
	const list = (path: string, dependency: string | undefined, problems: CodeProblem[]) => {
		const { file, owner } = describe(path, dependency);
		return problems.map(
			({ column, line, message }) => `  ${file}:${line}:${column}${owner}: ${message}`
		);
	};

	let found: (CodeProblem[] | undefined)[];
	let isComplete = true;
	const wrongDeclarations: string[] = [];
	try {
		const documents = target && (await readDocumentModules(target));
		const files = toFiles(components, documents);
		try {
			const { libraries, unreadable } = await selectLibraries(
				graph,
				project.manifest,
				dependencies,
				isMac
			);
			for (const { path, dependency } of unreadable) {
				const { file, owner } = describe(path, dependency);
				wrongDeclarations.push(`  ${file}${owner}: The file cannot be read`);
			}
			const result = check({
				files: [...files, ...emptyDocuments(files, documents)],
				libraries: libraries.map(({ code }) => code),
				projectName: graph.name,
				hasAllModules: documents !== undefined,
				isMac
			});
			found = result.files;
			libraries.forEach(({ path, dependency }, index) => {
				if (path) wrongDeclarations.push(...list(path, dependency, result.libraries[index]));
			});
			const missing = libraries.filter(({ code }) => !code).map(({ name }) => name);
			if (documents && missing.length > 0) noteMissing(missing, isMac);
		} catch (error) {
			debug("failed to check the project", error);
			isComplete = false;
			found = files.map(file => checkAlone(file, check, isMac));
		}
	} catch (error) {
		debug("failed to prepare the check", error);
		isComplete = false;
		found = components.map(() => undefined);
	}
	debug(`${components.length} components in ${(performance.now() - start).toFixed(1)} ms`);

	const problems: string[] = [];
	const unchecked: string[] = [];
	components.forEach((component, index) => {
		const path = component.details.path ?? join(project.paths.dir, component.filename);
		const dependency = graph.fromDependencies.components.get(component);
		const own = found[index];
		if (own) problems.push(...list(path, dependency, own));
		else unchecked.push(`  ${describe(path).file}`);
	});
	if (wrongDeclarations.length > 0) {
		warn(
			Message.DeclarationProblems,
			"These declaration files contain mistakes, so the checks do not use them:",
			wrongDeclarations
		);
	}
	if (problems.length > 0) {
		warn(Message.CodeProblems, "VBA cannot compile the code of these source files:", problems);
	}
	if (unchecked.length > 0) {
		warn(Message.CodeUnchecked, "The code of these files could not be checked:", unchecked);
	}
	const isValid = wrongDeclarations.length + problems.length + unchecked.length === 0;
	return { isValid, isComplete };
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

function noteMissing(libraries: string[], isMac: boolean): void {
	env.reporter.log(
		Message.DeclarationsMissing,
		`Undeclared names are not checked, because vbapm does not know what these libraries contain: ` +
			`${libraries.join(", ")}.\n` +
			`Run "vbapm declare"${isMac ? " on Windows" : ""} to describe them, or see ${DECLARATIONS_URL}\n`
	);
}

function warn(message: Message, intro: string, lines: string[]): void {
	const listed = lines.slice(0, MAX_LISTED_PROBLEMS);
	const rest = lines.length - listed.length;
	if (rest > 0) listed.push(`  and ${rest} more`);
	env.reporter.log(message, yellowBright(`WARN: ${intro}\n\n${listed.join("\n")}\n`));
}
