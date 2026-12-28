import { jest } from "@jest/globals";
import type { KnownProps } from "editorconfig";

let config: KnownProps = {};

await jest.unstable_mockModule("editorconfig", () => ({
	parse: async () => config
}));

async function format(code: string, options: KnownProps): Promise<string> {
	config = options;

	// Reset modules, since the transform caches the configuration by extension
	jest.resetModules();
	const { toSrc } = await import("../editor-config");
	const { Component } = await import("../../component");
	const { Codepage } = await import("../../encoding-sniffer");

	const graph = await toSrc({
		name: "editor-config-test",
		components: [new Component("module", code, Codepage.Unknown)],
		references: [],
		fromDependencies: { components: new Map(), references: new Map() }
	});
	return graph.components[0].code;
}

const name = 'Attribute VB_Name = "Module1"';

test.each([
	["CRLF by default", undefined, "\r\n"],
	["CRLF", "crlf", "\r\n"],
	["LF", "lf", "\n"]
] as const)("inserts the final newline as %s", async (_name, end_of_line, newLine) => {
	const options: KnownProps = { insert_final_newline: true };
	if (end_of_line) options.end_of_line = end_of_line;
	const expected = `${name}${newLine}' End${newLine}`;

	expect(await format(`${name}\r\n' End`, options)).toBe(expected);
	// An existing final newline is not duplicated
	expect(await format(`${name}\r\n' End\r\n`, options)).toBe(expected);
});

test("does not insert a final newline when it is not enabled", async () => {
	expect(await format(`${name}\r\n' End`, {})).toBe(`${name}\r\n' End`);
});
