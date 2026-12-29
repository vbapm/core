import { yellowBright } from "@timhall/ansi-colors";
import { ensureDir, writeFile } from "../utils/fs";
import { parallel } from "../utils/parallel";
import { basename, join } from "../utils/path";
import * as iconv from "iconv-lite";
import { env } from "../env";
import { Message } from "../messages";
import { escapeHtmlEntities, replaceUnmappedCharacters } from "./named-html-entities";
import { wrapVbaComment } from "./comment-continuations";
import { BuildGraph, ImportGraph } from "./build-graph";
import { Component } from "./component";
import { Codepage, codepageToLabel, getSystemCodepage } from "./encoding-sniffer";

const debug = env.debug("vbapm:build.encoding");
const debugLineEndings = env.debug("vbapm:build.line-endings");

/** Matches a CR or LF that is not part of a CRLF line ending. */
const LONE_LINE_ENDING = /\r(?!\n)|(?<!\r)\n/g;

export async function stageBuildGraph(
	graph: BuildGraph,
	staging: string,
	targetCodepage?: Codepage
): Promise<ImportGraph> {
	// VBA's Component.Import reads files in the system ANSI codepage,
	// so stage source files in that encoding — or the target encoding
	// if one was explicitly declared in the manifest.
	const targetCp = targetCodepage ?? getSystemCodepage();
	const targetLabel = codepageToLabel(targetCp);

	const components = await parallel(graph.components, async component => {
		const path = join(staging, component.filename);
		// Normalize first: comment wrapping reuses each line's existing ending,
		// or CRLF for a final comment that has none.
		const escapedText = normalizeLineEndings(component).replace(
			/^([ \t]*')([^\r\n]*)/gm,
			(_line, prefix: string, comment: string) => `${prefix}${escapeHtmlEntities(comment)}`
		);
		const mappedText = replaceUnmappedCharacters(
			escapedText,
			targetLabel,
			(original, replacement, index) => {
				debug(
					'🔄️ Replaced "%s" with "%s" in %s at character %d',
					original,
					replacement,
					component.details.path ?? component.filename,
					index + 1
				);
			}
		);
		// Entities are longer than the characters they replace, so comments can only
		// be wrapped to VBA's line limit once every replacement has been made.
		const stagedText = mappedText.replace(
			/^([ \t]*')([^\r\n]*)(\r\n|\r|\n|$)/gm,
			(_line, prefix: string, comment: string, lineEnding: string) =>
				`${wrapVbaComment(prefix, comment, lineEnding || "\r\n", component.name)}${lineEnding}`
		);
		const code = Buffer.from(iconv.encode(stagedText, targetLabel));

		await writeFile(path, code);

		if (component.binaryPath) {
			const binaryPath = join(staging, basename(component.binaryPath));
			if (!component.details.binary) {
				throw new Error(`Binary data missing for component "${component.name}"`);
			}

			await writeFile(binaryPath, component.details.binary);
		}

		return { name: component.name, path, type: component.type };
	});
	const powerQueriesDirectory = join(staging, "power-queries");
	if (graph.powerQueries?.length) await ensureDir(powerQueriesDirectory);
	const powerQueries = graph.powerQueries
		? await Promise.all(
				graph.powerQueries.map(async (query, index) => {
					const path = join(powerQueriesDirectory, `query-${index + 1}.pq`);
					await writeFile(path, Buffer.from(query.formula, "utf8"));
					return { name: query.name, path };
				})
			)
		: undefined;

	return {
		name: graph.name,
		components,
		references: graph.references,
		...(powerQueries ? { powerQueries } : {})
	};
}

/**
 * Get a component's code with CRLF line endings, as VBA expects on import.
 * The component itself is left unchanged.
 */
function normalizeLineEndings(component: Component): string {
	const { code } = component;
	const normalized = code.replace(LONE_LINE_ENDING, "\r\n");

	// Each converted line ending adds exactly one character
	const converted = normalized.length - code.length;
	if (converted === 0) return normalized;

	const path = component.details.path ?? component.filename;
	debugLineEndings("Converted %d line ending(s) to CRLF in %s", converted, path);

	// A file that only uses LF can be a deliberate choice, but mixed line endings
	// usually mean that a tool rewrote part of the file.
	// Converted code that contains both characters mixes at least two styles.
	if (code.includes("\r") && code.includes("\n")) {
		env.reporter.log(
			Message.MixedLineEndings,
			yellowBright(
				`WARN: Mixed line endings in "${path}" ` +
					`(${converted} not CRLF). They were converted to CRLF for the build only.\n` +
					`  Save the file with consistent line endings to remove this warning.`
			)
		);
	}

	return normalized;
}
