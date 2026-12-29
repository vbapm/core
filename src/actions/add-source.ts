import dedent from "@timhall/dedent";
import { yellowBright } from "@timhall/ansi-colors";
import { codepageToLabel, getSystemCodepage } from "../build/encoding-sniffer";
import { describeEncodingProblem, ENCODING_CHECK_GUIDE } from "../build/report-encoding-problems";
import { verifyEncoding } from "../build/verify-encoding";
import { env } from "../env";
import { CliError, ErrorCode } from "../errors";
import { loadManifest, Manifest, writeManifest } from "../manifest";
import { resolveSourceEncoding, shouldVerifyEncoding, Source } from "../manifest/source";
import { Message } from "../messages";
import { ensureDir, pathExists, readFile, writeFile } from "../utils/fs";
import { basename, dirname, extname, join } from "../utils/path";

const typeToExtension: { [type: string]: ".bas" | ".cls" } = {
	module: ".bas",
	class: ".cls"
};
const SUPPORTED_EXTENSIONS = [".bas", ".cls", ".pq"] as const;
type SourceExtension = (typeof SUPPORTED_EXTENSIONS)[number];

// VBA component names can contain Unicode letters (as supported by the local Code Page), numbers, and underscores, but must start with a letter or underscore
// The rule below is more permissive since we don't check if the letters are valid in the local Code Page, but it should be sufficient to prevent invalid names in most cases.
const VBA_COMPONENT_NAME = /^[\p{L}_][\p{L}\p{N}\p{M}_]*$/u;

export interface AddSourceOptions {
	name?: string;
	type?: string;
	dir?: string;
	dev: boolean;
}

export interface AddSourceResult {
	path: string;
	isNew: boolean;
	/** Encoding written to the entry because the file differs from the declared one. */
	encoding?: string;
}

export async function addSource(options: AddSourceOptions): Promise<AddSourceResult> {
	const { name, type, dir, dev } = options;
	const root = dir || env.cwd;

	if (!name) {
		throw new CliError(
			ErrorCode.AddNameRequired,
			dedent`
        "name" is required with vbapm add (e.g. vbapm add Module1).

        Try "vbapm help add" for more information.
      `
		);
	}

	const manifest = await loadManifest(root);
	const extension = getExtension(name, type);
	const hasPathParts = name.includes("/") || name.includes("\\");
	let path = hasPathParts ? join(root, name) : join(root, "src", name);
	if (!extname(path)) {
		path = `${path}${extension}`;
	}

	const componentName = basename(path, extname(path));
	if (!componentName) {
		throw new CliError(ErrorCode.AddInvalidName, `Invalid source name "${name}".`);
	}
	if (extension !== ".pq" && !VBA_COMPONENT_NAME.test(componentName)) {
		throw new CliError(
			ErrorCode.AddInvalidName,
			`Invalid VBA component name "${componentName}". Use Unicode letters, numbers, and underscores only, and do not start with a number.`
		);
	}

	const sectionName = dev ? "dev-src" : "src";
	const existingInSrc = manifest.src.find(
		source => source.name === componentName || source.path === path
	);
	const existingInDevSrc = manifest.devSrc.find(
		source => source.name === componentName || source.path === path
	);
	if (existingInSrc || existingInDevSrc) {
		const existingSection = existingInSrc ? "src" : "dev-src";
		throw new CliError(
			ErrorCode.AddSourceExists,
			`Source "${componentName}" already exists in [${existingSection}] and cannot be added to [${sectionName}].`
		);
	}

	const section = dev ? manifest.devSrc : manifest.src;

	const fileExists = await pathExists(path);

	if (!fileExists) {
		await ensureDir(dirname(path));
		await writeFile(path, template(componentName, extension));
	}

	const source: Source = {
		name: componentName,
		path
	};
	if (fileExists && extension !== ".pq") {
		const encoding = await findDifferentEncoding(source, section, manifest, root);
		if (encoding) source.encoding = encoding;
	}
	section.push(source);

	await writeManifest(manifest, root);

	return {
		path,
		isNew: !fileExists,
		...(source.encoding ? { encoding: source.encoding } : {})
	};
}

/**
 * Get the encoding of an existing file if it is not in the encoding that is declared
 * for it, so that it can be declared individually.
 *
 * @throws {CliError} If the file differs but its encoding cannot be determined.
 */
async function findDifferentEncoding(
	source: Source,
	section: Source[],
	manifest: Manifest,
	root: string
): Promise<string | undefined> {
	const declared = resolveSourceEncoding(
		section,
		source.path,
		root,
		manifest.srcProperties?.encoding
	);
	// Without a declared encoding, build and extract determine it or ask for it
	if (!declared) return;

	const local = codepageToLabel(getSystemCodepage());
	const problem = verifyEncoding(await readFile(source.path), declared, local);
	if (!problem) return;
	if (problem.isGuess && !shouldVerifyEncoding(section, source.path, root)) return;

	const { actual, isGuess, reason, severity } = problem;
	if (severity === "error" && reason === "mismatch" && actual) return actual.label;

	const message =
		`"${source.path}" ${severity === "error" ? "does" : "may"} not match ` +
		`the encoding declared for it, "${declared}":\n\n  ` +
		describeEncodingProblem(problem, declared).join("\n  ");
	if (severity === "error") {
		throw new CliError(
			ErrorCode.SourceEncodingMismatch,
			`${message}\n\nThe file was not added to vbaproject.toml.` +
				(isGuess ? `\nIf it is correct as it is, see:\n${ENCODING_CHECK_GUIDE}` : "")
		);
	}
	const hint = isGuess
		? '\n\nIf the file is correct, add "verify-encoding = false" to its entry in vbaproject.toml.'
		: "";
	env.reporter.log(Message.SourceEncodingMismatch, yellowBright(`WARN: ${message}${hint}`));
}

function getExtension(name: string, type?: string): SourceExtension {
	const fromName = extname(name).toLowerCase();
	const fromType = type && typeToExtension[type.toLowerCase()];

	if (fromName && !SUPPORTED_EXTENSIONS.includes(fromName as SourceExtension)) {
		throw new CliError(
			ErrorCode.AddUnsupportedType,
			`Unsupported source extension "${fromName}". Supported extensions are .bas, .cls, and .pq.`
		);
	}

	if (type && !fromType) {
		throw new CliError(
			ErrorCode.AddUnsupportedType,
			`Unsupported --type "${type}". Supported types are "module" and "class".`
		);
	}

	if (fromName && fromType && fromName !== fromType) {
		throw new CliError(
			ErrorCode.AddUnsupportedType,
			`Type "${type}" conflicts with extension "${fromName}".`
		);
	}

	if (fromName) return <SourceExtension>fromName;
	if (fromType) return fromType;

	return ".bas";
}

function template(name: string, extension: SourceExtension): string {
	if (extension === ".pq") {
		return "let\n    Source = null\nin\n    Source\n";
	}

	if (extension === ".cls") {
		return (
			dedent`
      VERSION 1.0 CLASS
      BEGIN
        MultiUse = -1  'True
      END
      Attribute VB_Name = "${name}"
      Attribute VB_GlobalNameSpace = False
      Attribute VB_Creatable = False
      Attribute VB_PredeclaredId = False
      Attribute VB_Exposed = False
    ` + "\n\n"
		);
	}

	return (
		dedent`
    Attribute VB_Name = "${name}"
    ` + "\n\n"
	);
}
