import dedent from "@timhall/dedent";
import * as iconv from "iconv-lite";
import jschardet from "jschardet";
import { env } from "../env";
import { CliError, ErrorCode } from "../errors";
import { resolveSourceEncoding, Source } from "../manifest/source";
import { Message } from "../messages";
import { Project } from "../project";
import { pathExists, readFile } from "../utils/fs";
import { extname, relative } from "../utils/path";
import { Component, extensionToType } from "./component";
import {
	Codepage,
	codepageToLabel,
	DEFAULT_SOURCE_ENCODING,
	getSystemCodepage,
	labelToCodepage,
	sniffEncoding,
	SUPPORTED_WINDOWS_CODEPAGE_LABELS
} from "./encoding-sniffer";
import { expandManifestSources } from "./expand-manifest-sources";

/*
  jschardet scores are low for VBA source, which is mostly ASCII. On the multilingual fixtures and
  a set of short comments, wrong guesses scored up to 0.17 and all guesses from 0.25 were right,
  but correct guesses for Western European text also stayed below 0.2. A score can therefore
  prove that a file is *not* in the local codepage, but never that it is.
*/

/** Score from which a guess is trusted, even if it is not the local codepage. */
export const TRUSTED_CONFIDENCE = 0.4;
/** Score from which a guess is too strong to ignore, but not strong enough to trust. */
export const DOUBTFUL_CONFIDENCE = 0.2;

/** jschardet names for supersets or equivalents of Windows codepages. */
const DETECTED_ALIASES: Record<string, string> = {
	gb18030: "windows-936",
	big5: "windows-950"
};

interface Guess {
	label: string;
	confidence: number;
}

export type Detection =
	/** Only 7-bit characters, so compatible with every encoding except UTF-16. */
	| { kind: "ascii" }
	/** Identified by a BOM, by valid multi-byte UTF-8 or by a match with the export. */
	| { kind: "certain"; label: string }
	/** Some Windows codepage, with the score of each candidate and the best one, if any. */
	| { kind: "codepage"; scores: Map<string, number>; guess?: Guess };

export interface InferredEncodings {
	/** Encoding shared by most files. */
	default: string;
	/** Encoding of each file that cannot use the default, by path. */
	exceptions: Map<string, string>;
	/** Files whose encoding could not be determined, with the best guess, by path. */
	undetermined: Map<string, Guess | undefined>;
}

/** What the host exported on this machine, to compare the files on disk with. */
export interface LocalExport {
	/** Label of the local codepage, which the host exports in. */
	label: string;
	/** Exported code, normalized with {@link normalizeCode}. */
	code: ReadonlySet<string>;
}

export function detectEncoding(buffer: Buffer, local?: LocalExport): Detection {
	const { encoding, hasBom } = sniffEncoding(buffer);
	if (encoding === "utf16le") return { kind: "certain", label: "utf-16le" };
	if (encoding === "utf16be") return { kind: "certain", label: "utf-16be" };
	if (encoding === "utf8") return { kind: "certain", label: hasBom ? "utf-8-bom" : "utf-8" };
	if (buffer.every(byte => byte < 0x80)) return { kind: "ascii" };

	// This has to come after UTF-8. If a UTF-8 file was built as the local codepage,
	// the workbook contains the garbled text, and its export matches the file too.
	if (local?.code.has(normalizeCode(iconv.decode(buffer, local.label)))) {
		return { kind: "certain", label: local.label };
	}

	const scores = new Map<string, number>();
	let guess: Guess | undefined;
	for (const result of jschardet.detectAll(buffer) as Array<{
		encoding: string | null;
		confidence: number;
	}>) {
		const detected = result.encoding?.toLowerCase() ?? "";
		const name = DETECTED_ALIASES[detected] ?? detected;
		if (!SUPPORTED_WINDOWS_CODEPAGE_LABELS.has(name)) continue;

		const label = canonicalLabel(name);
		const { confidence } = result;
		scores.set(label, Math.max(confidence, scores.get(label) ?? 0));
		if (!guess || confidence > guess.confidence) guess = { label, confidence };
	}
	return { kind: "codepage", scores, guess };
}

/**
 * Find the encoding shared by a set of files, and the files that differ from it.
 *
 * - A BOM or valid multi-byte UTF-8 is certain.
 * - So is the local codepage if the file decodes to exactly what was exported.
 * - A codepage guess is trusted from {@link TRUSTED_CONFIDENCE}.
 * - Other files are assumed to use the codepage that the trusted guesses agree
 *   on or the local one, whichever scores best among those that can decode them.
 *   They are undetermined if there is none, or if a doubtful guess contradicts it.
 * - ASCII files adopt the default, since ASCII is a subset of it.
 * - The default is UTF-8 if there are no other files, or in a tie.
 *
 * @param files - Contents of the files without a declared encoding, by path.
 * @param declared - Encodings already declared for other files.
 * @param localExport - Local codepage, assumed for files that nothing else identifies, and exported code.
 */
export function inferEncodings(
	files: Map<string, Buffer>,
	declared: string[],
	localExport: LocalExport
): InferredEncodings {
	const local = localExport.label;
	const detections = new Map(
		[...files].map(([path, data]) => [path, detectEncoding(data, localExport)])
	);

	const trusted = new Set<string>();
	for (const detection of detections.values()) {
		if (detection.kind === "codepage" && isTrusted(detection.guess)) {
			trusted.add(detection.guess.label);
		} else if (detection.kind === "certain" && detection.label === local) {
			trusted.add(local);
		}
	}
	// In order of preference when the scores are equal
	const assumed = trusted.size === 1 ? [...trusted, local] : [local];

	const resolved = new Map<string, string>();
	const undetermined = new Map<string, Guess | undefined>();
	for (const [path, detection] of detections) {
		if (detection.kind === "ascii") continue;
		if (detection.kind === "certain") {
			resolved.set(path, detection.label);
			continue;
		}

		const { guess, scores } = detection;
		const score = (label: string) => scores.get(label) ?? 0;
		const [label] = (isTrusted(guess) ? [guess.label] : assumed)
			.filter(candidate => canDecode(files.get(path)!, candidate))
			.sort((a, b) => score(b) - score(a));
		const isDoubtful =
			guess !== undefined && guess.label !== label && guess.confidence >= DOUBTFUL_CONFIDENCE;
		if (isDoubtful || !label) undetermined.set(path, guess);
		else resolved.set(path, label);
	}

	const counts = new Map<string, number>();
	for (const label of [...declared.map(canonicalLabel), ...resolved.values()]) {
		counts.set(label, (counts.get(label) ?? 0) + 1);
	}
	// Start from the default so that it wins ties
	let common = DEFAULT_SOURCE_ENCODING;
	for (const [label, count] of counts) {
		if (count > (counts.get(common) ?? 0)) common = label;
	}

	const exceptions = new Map<string, string>();
	for (const [path, detection] of detections) {
		const label =
			detection.kind === "ascii" && common.startsWith("utf-16")
				? DEFAULT_SOURCE_ENCODING
				: resolved.get(path);
		if (label && label !== common) exceptions.set(path, label);
	}

	return { default: common, exceptions, undetermined };
}

/**
 * Declare the encoding of the source files in the manifest if `[source]` has no
 * `encoding` yet, based on the files that are already on disk. A project without
 * source files, or with ASCII files only, gets {@link DEFAULT_SOURCE_ENCODING}.
 *
 * This only updates the manifest in memory.
 *
 * @param exported - Components that the host just exported, converted to source.
 * @returns Whether the manifest was changed.
 * @throws {CliError} If the encoding of a file cannot be determined.
 */
export async function declareSourceEncodings(
	project: Project,
	exported: Component[]
): Promise<boolean> {
	const { manifest, paths } = project;
	if (manifest.srcProperties?.encoding !== undefined) return false;

	const files = new Map<string, Buffer>();
	const owners = new Map<string, { sources: Source[]; source: Source }>();
	const declared: string[] = [];
	for (const sources of [manifest.src, manifest.devSrc]) {
		for (const [path, source] of expandManifestSources(sources, paths.dir)) {
			const label = resolveSourceEncoding(sources, path, paths.dir);
			if (label) {
				declared.push(label);
			} else if (!files.has(path) && (await pathExists(path))) {
				files.set(path, await readFile(path));
				owners.set(path, { sources, source });
			}
		}
	}

	const inferred = inferEncodings(files, declared, {
		label: codepageToLabel(getSystemCodepage()),
		code: new Set(exported.map(component => normalizeCode(component.code)))
	});

	// Prepare the entries first, so that nothing is changed if one of them fails
	const updates: Array<() => void> = [];
	for (const [path, encoding] of inferred.exceptions) {
		const { sources, source } = owners.get(path)!;
		if (!source.path.includes("*")) {
			updates.push(() => (source.encoding = encoding));
			continue;
		}

		// An individual entry takes precedence over the wildcard. Its key has to
		// be the component name, which may already be used by the wildcard.
		const type = extensionToType[extname(path)];
		const name = new Component(type, files.get(path)!, labelToCodepage(encoding), { path }).name;
		if (sources.some(existing => existing.name === name)) {
			inferred.undetermined.set(path, { label: encoding, confidence: 1 });
		} else {
			updates.push(() => sources.push({ name, path, encoding }));
		}
	}

	if (inferred.undetermined.size > 0) {
		const list = [...inferred.undetermined]
			.map(([path, guess]) => {
				const hint = guess ? ` (best guess: ${guess.label})` : "";
				return `  ${relative(paths.dir, path)}${hint}`;
			})
			.join("\n");
		throw new CliError(
			ErrorCode.SourceEncodingUndetermined,
			dedent`
        Unable to set the encoding of these source files automatically:
      ` +
				`\n\n${list}\n\n` +
				dedent`
        Please declare it in vbaproject.toml, with "encoding" under [source] for all files
        or on the individual entries under [source.files]. No source file was changed.
      `
		);
	}

	for (const update of updates) update();
	manifest.srcProperties = { ...manifest.srcProperties, encoding: inferred.default };

	const exceptions = [...inferred.exceptions]
		.map(([path, encoding]) => `\n  ${relative(paths.dir, path)}: ${encoding}`)
		.join("");
	env.reporter.log(
		Message.SourceEncodingDeclared,
		`Set the source encoding to "${inferred.default}" in vbaproject.toml` +
			(exceptions && `, except for:${exceptions}`)
	);
	return true;
}

/** Ignore line endings and trailing whitespace, which Git and .editorconfig may change. */
export function normalizeCode(code: string): string {
	return code.replace(/[ \t]*(?:\r\n|\r|\n)/g, "\n").trimEnd();
}

function isTrusted(guess: Guess | undefined): guess is Guess {
	return guess !== undefined && guess.confidence >= TRUSTED_CONFIDENCE;
}

function canDecode(buffer: Buffer, label: string): boolean {
	// iconv-lite decodes the unassigned bytes of some codepages to C1 control characters
	return !/[\u0080-\u009F\uFFFD]/.test(iconv.decode(buffer, label));
}

/** Use one label per encoding, but keep the BOM variant of UTF-8 separate. */
function canonicalLabel(label: string): string {
	if (/^utf-?8-bom$/i.test(label)) return "utf-8-bom";
	const codepage = labelToCodepage(label);
	return codepage === Codepage.Unknown ? label : codepageToLabel(codepage);
}
