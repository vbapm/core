import dedent from "@timhall/dedent";
import { env } from "../env";
import { CliError, ErrorCode } from "../errors";
import { ensureDir, pathExists } from "../utils/fs";
import { join } from "../utils/path";
import { initProject } from "./init-project";

export interface CreateOptions {
	name: string;
	target?: string;
	from?: string;
	pkg: boolean;
	git: boolean;
	configTemplates: boolean;
	background?: boolean;
}

export async function createProject(options: CreateOptions) {
	if (!options || !options.name) {
		throw new CliError(
			ErrorCode.NewNameRequired,
			dedent`
        "name" is required with vbapm new (e.g. vbapm new project-name).

        Try "vbapm help new" for more information.
      `
		);
	}

	let { name, target, from, pkg, git, configTemplates, background } = options;

	// Load target from extension (if given)
	if (!target && !from && name.includes(".")) {
		const parts = name.split(".");
		target = parts.pop();
		name = parts.join(".");
	}
	if (!pkg && !target && !from) {
		throw new CliError(
			ErrorCode.NewTargetRequired,
			dedent`
        .TYPE, --target, or --from is required for vbapm projects.
        (e.g. vbapm new project.name.TYPE)

        Try "vbapm help new" for more information.
      `
		);
	}

	const dir = join(env.cwd, name);

	if (await pathExists(dir)) {
		throw new CliError(
			ErrorCode.NewDirExists,
			`A directory for "${name}" already exists: "${dir}". `
		);
	}

	await ensureDir(dir);
	await initProject({ name, dir, target, from, pkg, git, configTemplates, background });
}
