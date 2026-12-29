import { KnownProps, parse } from "editorconfig";
import { env } from "../../env";
import { parallel } from "../../utils/parallel";
import { extname } from "../../utils/path";
import { BY_LINE } from "../../utils/text";
import { BuildGraph } from "../build-graph";
import { Component } from "../component";

const debug = env.debug("vbapm:editor-config");
const cache: Map<string, KnownProps> = new Map();

export async function toCompiled(graph: BuildGraph): Promise<BuildGraph> {
	return graph;
}

export async function toSrc(graph: BuildGraph): Promise<BuildGraph> {
	// First, normalize line-endings to CRLF
	const { name, references, fromDependencies } = graph;
	const components = await parallel(graph.components, formatComponent);

	return { name, components, references, fromDependencies };
}

async function formatComponent(component: Component): Promise<Component> {
	const { end_of_line, trim_trailing_whitespace, insert_final_newline } =
		await loadEditorConfig(component);
	const newLine = end_of_line === "lf" ? "\n" : "\r\n";

	const code = component.code;
	const lines = code.split(BY_LINE);
	const transformedCode = lines
		.map(trim_trailing_whitespace ? trimTrailingWhitespace : passthrough)
		.join(newLine);

	component.code = insert_final_newline
		? insertFinalNewline(transformedCode, newLine)
		: transformedCode;

	return component;
}

async function loadEditorConfig(component: Component): Promise<KnownProps> {
	const extension = extname(component.filename);
	if (cache.has(extension)) return cache.get(extension)!;

	const config = (await parse(component.filename)) as KnownProps;
	cache.set(extension, config);

	debug(`Formatting ${extension} with`, config);

	return config;
}

function trimTrailingWhitespace(line: string): string {
	return line.trimEnd();
}

function insertFinalNewline(code: string, newLine: string): string {
	return code.endsWith(newLine) ? code : code + newLine;
}

function passthrough(line: string): string {
	return line;
}
