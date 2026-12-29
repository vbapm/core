import dedent from "@timhall/dedent";
import { yellowBright } from "@timhall/ansi-colors";
import { env } from "../env";
import { CliError, ErrorCode } from "../errors";
import { Manifest, formatManifest, formatManifestToToml } from "../manifest";
import { TargetType } from "../manifest/target";
import { Message } from "../messages";
import { initProject as init, Project } from "../project";
import { declareSourceEncodings } from "../build";
import { DEFAULT_SOURCE_ENCODING } from "../build/encoding-sniffer";
import { expandManifestSources } from "../build/expand-manifest-sources";
import { addTarget } from "../targets/add-target";
import { copy, ensureDir, pathExists, writeFile } from "../utils/fs";
import { init as git_init } from "../utils/git";
import { basename, dirname, extname, isSamePath, join, resolve } from "../utils/path";
import { fileURLToPath } from "node:url";

const TEMPLATE_FILES = [
	{ source: "template.gitignore", target: ".gitignore" },
	{ source: "template.gitattributes", target: ".gitattributes" },
	{ source: "template.editorconfig", target: ".editorconfig" }
];

async function copyTemplateConfigFiles(dir: string) {
	const templatesDir = fileURLToPath(new URL("./templates/", import.meta.url));

	for (const { source, target } of TEMPLATE_FILES) {
		await copy(join(templatesDir, source), join(dir, target));
	}
}

export interface InitOptions {
	name?: string;
	dir?: string;
	target?: string;
	from?: string;
	pkg: boolean;
	git: boolean;
	configTemplates: boolean;
	listAll?: boolean;
	background?: boolean;
}

export async function initProject(options: InitOptions) {
	let {
		name,
		dir = env.cwd,
		target: targetType,
		from,
		pkg: asPackage,
		git,
		configTemplates,
		listAll,
		background
	} = options;

	if (await pathExists(join(dir, "vbaproject.toml"))) {
		throw new CliError(
			ErrorCode.InitAlreadyInitialized,
			`A vbapm project already exists in this directory.`
		);
	}

	if (from && !(await pathExists(from))) {
		throw new CliError(ErrorCode.FromNotFound, `The "from" document was not found at "${from}".`);
	}
	if (from) from = resolve(from);

	name = name || (from ? basename(from, extname(from)) : basename(dir));

	if (!name) {
		throw new CliError(
			ErrorCode.InitNameRequired,
			dedent`
        Unable to determine name from current directory or --from.
        --name NAME is required to initialize this project.
      `
		);
	}
	if (!targetType && !from && name.includes(".")) {
		const parts = name.split(".");
		targetType = parts.pop();
		name = parts.join(".");
	}

	if (!asPackage && !targetType && !from) {
		throw new CliError(
			ErrorCode.InitTargetRequired,
			dedent`
        --target or --from is required for vbapm projects.
        (e.g. vbapm init --target xlsm)
      `
		);
	}

	await ensureDir(join(dir, "src"));

	if (configTemplates) {
		await copyTemplateConfigFiles(dir);
	}

	if (git && !(await pathExists(join(dir, ".git")))) {
		await git_init(dir);
	}

	const project = await init(name, dir, {
		type: asPackage ? "package" : "project"
	});
	project.manifest.srcProperties = {
		encoding: DEFAULT_SOURCE_ENCODING
	};

	// When importing from a workbook at the project root, default build-dir to "."
	// so the built file is written alongside the source workbook
	if (from && isSamePath(dirname(from), dir)) {
		project.manifest.buildDir = ".";
		project.paths.build = join(dir, ".");
		project.paths.backup = join(dir, ".", ".backup");
	}

	if (from) {
		targetType = extname(from).replace(".", "");
	}
	if (targetType) {
		const dependencies: Manifest[] = [];
		await addTarget(<TargetType>targetType, { project, dependencies }, { from, background });
	}

	// Write default wildcard [source.files] entries and [source] for new
	// projects.  Skip when --list-all (explicit individual listing) or
	// --from (importing from existing workbook, which already has
	// individual entries from addTarget).
	// Write as a fresh TOML file (not patch) since applyChangeset already
	// wrote individual entries — patching from individual to wildcard keys
	// produces garbled output.
	if (!listAll && !from) {
		project.manifest.srcProperties = {
			...project.manifest.srcProperties,
			subfolders: {
				Objects: "Excel Objects",
				Forms: "Forms",
				Modules: "Modules",
				Classes: "Class Modules"
			}
		};
		project.manifest.src = [
			{ name: "Objects", path: "src/Excel Objects/**/*.cls" },
			{ name: "Forms", path: "src/Forms/**/*.frm" },
			{ name: "Modules", path: "src/Modules/**/*.bas" },
			{ name: "Classes", path: "src/Class Modules/**/*.cls" }
		];
		await declareExistingEncodings(project);
	}

	// Write as a fresh TOML file (not patched onto the existing manifest)
	// since applyChangeset may have already written individual entries.
	// formatManifestToToml patches into a minimal template so
	// [source.files] entries stay on separate lines.
	const toml = await formatManifestToToml(formatManifest(project.manifest, project.paths.dir));
	await writeFile(join(project.paths.dir, "vbaproject.toml"), toml);
}

/**
 * The default wildcards also register files that were in the folder already.
 * Declare their actual encoding, since reading them as UTF-8 could damage them.
 */
async function declareExistingEncodings(project: Project): Promise<void> {
	const { manifest, paths } = project;
	if (expandManifestSources(manifest.src, paths.dir).size === 0) return;

	delete manifest.srcProperties?.encoding;
	try {
		await declareSourceEncodings(project, []);
	} catch (err) {
		if (!(err instanceof CliError) || err.code !== ErrorCode.SourceEncodingUndetermined) throw err;

		// Without a declared encoding, build and extract stop instead of guessing
		env.reporter.log(Message.SourceEncodingUndetermined, yellowBright(`WARN: ${err.message}`));
	}
}
