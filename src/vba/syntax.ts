import { readFileSync } from "node:fs";

export interface SyntaxProblem {
	/** Stable name of the kind of problem. */
	kind: string;
	message: string;
	/** Line in the code, starting at 1. */
	line: number;
	/** Column in UTF-16 units, starting at 1. */
	column: number;
}

/** What the WebAssembly module exports. Positions are in its memory. */
interface SyntaxModule {
	memory: WebAssembly.Memory;
	/** Prepare the memory for code of this length in bytes. */
	input(length: number): number;
	/** Check the code and return the length of the result in bytes. */
	check(): number;
	output(): number;
}

// In lib/, the module is copied next to the bundled files
const MODULE_URL = new URL("./vba_syntax.wasm", import.meta.url);

let syntax: SyntaxModule | undefined;

/**
 * Find the syntax errors in the code of a component.
 *
 * @throws If the module cannot be loaded or fails. The next call starts with a new instance.
 */
export function checkSyntax(code: string): SyntaxProblem[] {
	syntax ??= loadModule();
	try {
		const bytes = new TextEncoder().encode(code);
		const input = syntax.input(bytes.length);
		// The memory can move when it grows, so it is read again after each call
		new Uint8Array(syntax.memory.buffer, input, bytes.length).set(bytes);

		const length = syntax.check();
		const output = new Uint8Array(syntax.memory.buffer, syntax.output(), length);
		return JSON.parse(new TextDecoder().decode(output));
	} catch (error) {
		// Its memory is in an unknown state after a failure
		syntax = undefined;
		throw error;
	}
}

function loadModule(): SyntaxModule {
	const module = new WebAssembly.Module(readFileSync(MODULE_URL));
	return new WebAssembly.Instance(module).exports as SyntaxModule;
}
