import dedent from "@timhall/dedent";
import { env } from "../env";
import { CliError, ErrorCode } from "../errors";
import { writeManifest } from "../manifest";
import { Reference } from "../manifest/reference";
import { fetchDependencies, loadProject } from "../project";
import { ensureDir, pathExists } from "../utils/fs";
import { dirname, join } from "../utils/path";
import { runPowerShell } from "../utils/powershell";
import { joinCommas } from "../utils/text";
import { INCLUDED_LIBRARIES, loadLibrary } from "../vba/libraries";

export interface DeclaredLibrary {
	name: string;
	path: string;
}

const FOLDER = "declarations";

/**
 * Write the declaration files of libraries that are installed on this computer, and list them in the
 * manifest.
 *
 * @param names - Names of references of the project or of its dependencies. By default, all the ones
 *   without a declaration file.
 */
export async function declareLibraries(names: string[] = []): Promise<DeclaredLibrary[]> {
	if (!env.isWindows) {
		throw new CliError(
			ErrorCode.DeclareUnsupportedPlatform,
			"The declare command is only supported on Windows. The files that it writes can be used anywhere."
		);
	}
	const script = join(env.scripts, "declare.ps1");
	if (!(await pathExists(script))) {
		throw new CliError(ErrorCode.RunScriptNotFound, `Script not found at "${script}".`);
	}

	const project = await loadProject();
	const { manifest } = project;
	const dependencies = await fetchDependencies(project);
	const references = [
		...manifest.references,
		...manifest.devReferences,
		...dependencies.flatMap(dependency => dependency.references)
	];
	const declared = [manifest, ...dependencies].flatMap(({ declarations = [] }) => declarations);
	const selected = names.length
		? names.map(name => findReference(references, name))
		: references.filter(
				({ name, guid, peer }) =>
					!peer && !isIncluded(guid) && !declared.some(other => isSame(other.name, name))
			);

	const result = new Map<string, DeclaredLibrary>();
	for (const { name, guid, major, minor } of selected) {
		if (result.has(name.toLowerCase())) continue;

		const declarations = (manifest.declarations ??= []);
		let declaration = declarations.find(other => isSame(other.name, name));
		const path = declaration?.path ?? join(project.paths.dir, FOLDER, `${name}.d.vba`);
		const version = `${major}.${minor}`;
		await ensureDir(dirname(path));
		try {
			const numbers = ["-Major", String(major), "-Minor", String(minor)];
			await runPowerShell(script, ["-Output", path, "-Guid", guid, ...numbers]);
		} catch (error: any) {
			throw new CliError(
				ErrorCode.DeclareFailed,
				dedent`
          Failed to read the library "${name}" (${guid}, version ${version}).

          It must be installed on this computer.
        `,
				error
			);
		}
		if (!declaration) {
			declaration = { name, path };
			declarations.push(declaration);
			await writeManifest(manifest, project.paths.dir);
		}
		result.set(name.toLowerCase(), declaration);
	}
	return [...result.values()];
}

function findReference(references: Reference[], name: string): Reference {
	const reference = references.find(other => isSame(other.name, name));
	if (!reference) {
		const available = references.filter(({ peer }) => !peer).map(other => `"${other.name}"`);
		throw new CliError(
			ErrorCode.DeclareUnknownReference,
			dedent`
        "${name}" is not in the [references] of the project or of its dependencies.

        ${available.length ? `They have ${joinCommas(available)}.` : "They have none."}
      `
		);
	}
	if (reference.peer) {
		throw new CliError(
			ErrorCode.DeclareUnknownReference,
			`"${name}" is a VBA project (peer = true), and the declare command only supports libraries.`
		);
	}
	return reference;
}

/** Whether vbapm already has the file. */
function isIncluded(guid: string): boolean {
	return INCLUDED_LIBRARIES.some(name => isSame(loadLibrary(name).guid ?? "", guid));
}

function isSame(left: string, right: string): boolean {
	return left.toLowerCase() === right.toLowerCase();
}
