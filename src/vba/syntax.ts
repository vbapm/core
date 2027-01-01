import { runChecker } from "./checker";

export interface CodeProblem {
	/** Stable name of the kind of problem. */
	kind: string;
	message: string;
	/** Line in the code, starting at 1. */
	line: number;
	/** Column in UTF-16 units, starting at 1. */
	column: number;
}

/**
 * Find the syntax errors in the code of a component.
 *
 * @throws If the checker cannot be loaded or fails.
 */
export function checkSyntax(code: string): CodeProblem[] {
	return runChecker("check", new TextEncoder().encode(code)) as CodeProblem[];
}
