import { readFileSync } from "node:fs";

/** What the WebAssembly module exports. Positions are in its memory. */
interface CheckerModule {
	memory: WebAssembly.Memory;
	/** Prepare the memory for an input of this length in bytes. */
	input(length: number): number;
	/** Check the syntax of a file and return the length of the result in bytes. */
	check(): number;
	/** Check a project and return the length of the result in bytes. */
	check_project(): number;
	output(): number;
}

// In lib/, the module is copied next to the bundled files
const MODULE_URL = new URL("./vba_syntax.wasm", import.meta.url);

let checker: CheckerModule | undefined;

/**
 * Give an input to the VBA checker and read its result.
 *
 * @throws If the module cannot be loaded or fails. The next call starts with a new instance.
 */
export function runChecker(name: "check" | "check_project", bytes: Uint8Array): unknown {
	checker ??= loadModule();
	try {
		const input = checker.input(bytes.length);
		// The memory can move when it grows, so it is read again after each call
		new Uint8Array(checker.memory.buffer, input, bytes.length).set(bytes);

		const length = checker[name]();
		const output = new Uint8Array(checker.memory.buffer, checker.output(), length);
		return JSON.parse(new TextDecoder().decode(output));
	} catch (error) {
		// Its memory is in an unknown state after a failure
		checker = undefined;
		throw error;
	}
}

function loadModule(): CheckerModule {
	const module = new WebAssembly.Module(readFileSync(MODULE_URL));
	return new WebAssembly.Instance(module).exports as unknown as CheckerModule;
}
