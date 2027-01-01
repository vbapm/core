import { manifestOk } from "../errors";
import { isObject, isString } from "../utils/is";
import { join, relative } from "../utils/path";

/*
  # Declaration

  A file that describes a library for the checks of `vba build`. It is never added to the target.

  declarations: { [library name]: path }
*/

export interface Declaration {
	/** The name of the library, as in `[references]`. */
	name: string;
	path: string;
}

const EXTENSION = ".d.vba";

const EXAMPLE = `Example vbaproject.toml:

  [declarations]
  Scripting = "declarations/Scripting.d.vba"`;

export function isDeclarationPath(path: string): boolean {
	return path.toLowerCase().endsWith(EXTENSION);
}

export function parseDeclarations(value: any, dir: string): Declaration[] {
	manifestOk(isObject(value), `[declarations] is invalid. \n\n${EXAMPLE}.`);

	return Object.entries(value).map(([name, path]) => {
		manifestOk(
			isString(path) && isDeclarationPath(path),
			`Declaration <${name}> is invalid, it must be the path of a ${EXTENSION} file. \n\n${EXAMPLE}.`
		);
		return { name, path: join(dir, path as string) };
	});
}

export function formatDeclarations(declarations: Declaration[], dir: string): object {
	return Object.fromEntries(declarations.map(({ name, path }) => [name, relative(dir, path)]));
}
