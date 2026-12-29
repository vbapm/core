import { yellowBright } from "@timhall/ansi-colors";
import { env } from "../env";
import { CliError, ErrorCode } from "../errors";
import { Manifest } from "../manifest";
import { Source, sourcePathMatches } from "../manifest/source";
import { Message } from "../messages";
import { Project } from "../project";
import { basename, extname, relative } from "../utils/path";
import { Component, extensionToType } from "./component";
import { labelToCodepage } from "./encoding-sniffer";
import { EncodingProblem } from "./verify-encoding";

export interface SourceEncodingProblem extends EncodingProblem {
	path: string;
	/** Content of the file. */
	data: Buffer;
	/** Entry that the file was loaded from. */
	source: Source;
	manifest: Manifest;
}

const MAX_LISTED_CHARACTERS = 5;

/**
 * Explains how to check a file before setting `verify-encoding = false`. Errors link to it
 * instead of naming the setting, so that it is not used to hide a file that a tool broke.
 */
export const ENCODING_CHECK_GUIDE =
	"https://github.com/vbapm/core/blob/main/docs/guides/encoding-check.md";

/**
 * Show a warning for uncertain problems and for those in dependencies, which the user
 * cannot fix, and stop on the others.
 *
 * @throws {CliError} If a source file of the project is not in its declared encoding.
 */
export function reportEncodingProblems(project: Project, problems: SourceEncodingProblem[]): void {
	const errors: SourceEncodingProblem[] = [];
	const warnings: SourceEncodingProblem[] = [];
	for (const problem of [...problems].sort((a, b) => (a.path < b.path ? -1 : 1))) {
		const isOwn = problem.manifest === project.manifest;
		(isOwn && problem.severity === "error" ? errors : warnings).push(problem);
	}

	if (warnings.length > 0) {
		const list = warnings.map(problem => describe(project, problem)).join("\n\n");
		const canHide = warnings.some(
			({ isGuess, manifest }) => isGuess && manifest === project.manifest
		);
		const hint = canHide
			? '\nIf a file is correct, add "verify-encoding = false" to its entry in vbaproject.toml.\n'
			: "";
		env.reporter.log(
			Message.SourceEncodingMismatch,
			yellowBright(
				`WARN: The content of these source files may not match their declared encoding:\n\n${list}\n${hint}`
			)
		);
	}
	if (errors.length === 0) return;

	const list = errors.map(problem => describe(project, problem)).join("\n\n");
	throw new CliError(
		ErrorCode.SourceEncodingMismatch,
		`The content of these source files does not match their declared encoding:\n\n${list}\n\n` +
			"An editor, a coding agent or another tool may have saved them in another encoding." +
			suggestEntries(project, errors) +
			(errors.some(({ isGuess }) => isGuess)
				? `\n\nIf you have checked a file and it is correct as it is, see:\n${ENCODING_CHECK_GUIDE}`
				: "")
	);
}

/** Describe what is wrong with a file, without its location. */
export function describeEncodingProblem(problem: EncodingProblem, declared: string): string[] {
	const { actual, reason, severity, unsupported } = problem;
	if (reason === "lost") {
		return [
			`It contains "\uFFFD", which replaces characters that a tool could not read.`,
			"If it is not intentional, restore the file from version control or a backup."
		];
	}
	if (reason === "mixed") {
		return [
			"Some lines are saved as UTF-8 and others are not.",
			"Convert the whole file to a single encoding."
		];
	}

	if (reason === "missing-bom") {
		const isDeclared = /^utf-?16/i.test(declared);
		return [
			`It is saved as "${actual!.label}" without a byte order mark (BOM), which UTF-16 files must have.`,
			`Save it in its declared encoding${isDeclared ? ", with a BOM" : ""}.`
		];
	}

	const lines: string[] = [];
	if (!actual) {
		lines.push(
			`It contains bytes that are not valid in "${declared}".`,
			"Its actual encoding could not be determined."
		);
	} else if (actual.certain) lines.push(`It is saved as "${actual.label}".`);
	else if (severity === "warning") {
		lines.push(
			`It could be saved as "${actual.label}" instead.`,
			"Check that its non-ASCII characters are correct in the built file."
		);
	} else lines.push(`It is probably saved as "${actual.label}".`);

	if (unsupported.length > 0) {
		const listed = unsupported.slice(0, MAX_LISTED_CHARACTERS).map(character => {
			const codePoint = character.codePointAt(0)!.toString(16).toUpperCase().padStart(4, "0");
			return `${character} (U+${codePoint})`;
		});
		const rest = unsupported.length - listed.length;
		lines.push(
			`It contains characters that do not exist in "${declared}": ` +
				listed.join(", ") +
				(rest > 0 ? ` and ${rest} more` : "")
		);
	}
	return lines;
}

function describe(project: Project, problem: SourceEncodingProblem): string {
	const { line, manifest, path } = problem;
	const { label, location } = findDeclaration(project, problem);
	const owner = manifest === project.manifest ? "" : ` of "${manifest.name}"`;

	return [
		`  ${relative(project.paths.dir, path).replace(/\\/g, "/")}${line ? `:${line}` : ""}`,
		`Declared as "${label}" in ${location}${owner}.`,
		...describeEncodingProblem(problem, label)
	].join("\n    ");
}

function findDeclaration(
	project: Project,
	{ path, manifest, source }: SourceEncodingProblem
): { label: string; location: string } {
	const isDev = manifest.devSrc.includes(source);
	const matching = (isDev ? manifest.devSrc : manifest.src).filter(
		({ encoding, path: pattern }) => encoding && sourcePathMatches(pattern, path, project.paths.dir)
	);
	// Same precedence as resolveSourceEncoding
	const entry = matching.find(({ path }) => !path.includes("*")) ?? matching[0];
	if (!entry) return { label: manifest.srcProperties!.encoding!, location: "[source]" };

	const section = isDev ? "[dev-src]" : "[source.files]";
	return { label: entry.encoding!, location: `${section} "${entry.name}"` };
}

/** Suggest manifest entries for the files that are readable in another encoding. */
function suggestEntries(project: Project, problems: SourceEncodingProblem[]): string {
	const { devSrc, src } = project.manifest;
	const entries = new Map<string, string[]>();
	let canSaveAll = true;
	for (const problem of problems) {
		const { actual, data, path, source, unsupported } = problem;
		if (problem.reason !== "mismatch" || !actual) continue;
		if (unsupported.length > 0) canSaveAll = false;

		const isDev = devSrc.includes(source);
		const isWildcard = source.path.includes("*");
		const name = isWildcard ? readName(path, data, actual.label) : source.name;
		// A new entry cannot have the same key as the wildcard
		if (isWildcard && (isDev ? devSrc : src).some(existing => existing.name === name)) continue;

		const binary = source.binary ? `binary = ${formatPath(project, source.binary)}, ` : "";
		// Only ASCII keys can be written without quotes
		const key = /^[\w-]+$/.test(name) ? name : JSON.stringify(name);
		const section = isDev ? "[dev-src]" : "[source.files]";
		entries.set(section, [
			...(entries.get(section) ?? []),
			`  ${key} = { path = ${formatPath(project, path)}, ${binary}encoding = "${actual.label}" }`
		]);
	}
	if (entries.size === 0) return "";

	const intro = canSaveAll
		? "Save them in their declared encoding, or declare the actual one in vbaproject.toml:"
		: "To build them as they are, declare their actual encoding in vbaproject.toml:";
	const sections = [...entries].map(([section, lines]) => `  ${section}\n${lines.join("\n")}`);
	return `\n${intro}\n\n${sections.join("\n\n")}`;
}

function formatPath(project: Project, path: string): string {
	return JSON.stringify(relative(project.paths.dir, path).replace(/\\/g, "/"));
}

function readName(path: string, data: Buffer, encoding: string): string {
	const extension = extname(path);
	try {
		return new Component(extensionToType[extension], data, labelToCodepage(encoding)).name;
	} catch {
		return basename(path, extension);
	}
}
