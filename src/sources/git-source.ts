import dedent from "@timhall/dedent";
import { open, rm } from "fs/promises";
import { stringify as stringifyQuery } from "querystring";
import { findBinaryPath } from "../build/component";
import { env } from "../env";
import { CliError, ErrorCode } from "../errors";
import { loadManifest, Manifest } from "../manifest";
import {
	DEFAULT_BRANCH,
	Dependency,
	GitDependency,
	isPathDependency,
	normalizeGitUrl
} from "../manifest/dependency";
import { download } from "../utils/download";
import { pathExists, readFile, tmpFile } from "../utils/fs";
import { findCommit } from "../utils/git";
import { dirname, extname, isAbsolute, join, relative } from "../utils/path";
import { UnzipFile } from "../utils/zip";
import { extractOnce } from "./extract-once";
import {
	getRegistrationId,
	getRegistrationSource,
	Registration,
	toDependency
} from "./registration";
import { Source } from "./source";

const GITHUB = /^https:\/\/github\.com\/([\w.-]+)\/([\w.-]+)$/i;
const COMMIT = /^[0-9a-f]{40}$/;

interface Repository {
	url: string;
	/** Name of its folders in the cache, without the commit. */
	id: string;
}

interface Checkout {
	commit: string;
	dir: string;
}

/**
 * Packages in public GitHub repositories.
 *
 * A repository is downloaded as the archive of a commit. Its folder in the cache has the name of the
 * commit, so it never changes and the packages of a repository share it.
 */
export class GitSource implements Source {
	private cache: string;
	private checkouts = new Map<string, Promise<Checkout>>();

	constructor(cache = join(env.sources, "git")) {
		this.cache = cache;
	}

	async resolve(value: Dependency): Promise<Registration[]> {
		const dependency = <GitDependency>value;
		const { name, tag, directory } = dependency;
		const repository = getRepository(dependency);
		const branch =
			tag || dependency.rev ? dependency.branch : (dependency.branch ?? DEFAULT_BRANCH);

		const revision =
			dependency.rev?.toLowerCase() ?? (await getCommit(name, repository, { branch, tag }));
		const { commit, dir } = await this.checkout(name, repository, revision);
		const manifest = await loadPackage(dependency, dir);
		const { version, dependencies } = manifest;

		const details: Record<string, string> = {
			...(tag && { tag }),
			...(branch && { branch }),
			rev: commit,
			...(directory && { directory })
		};
		const registration: Registration = {
			id: getRegistrationId(manifest),
			source: getRegistrationSource("git", repository.url, stringifyQuery(details)),
			name,
			version,
			dependencies
		};
		return [registration];
	}

	async fetch(registration: Registration): Promise<string> {
		const dependency = <GitDependency>toDependency(registration);
		const { name, rev, directory } = dependency;
		const { dir } = await this.checkout(name, getRepository(dependency), rev!);
		// A locked package was not loaded by resolve
		await loadPackage(dependency, dir);
		return directory ? join(dir, directory) : dir;
	}

	/** Download a repository, unless it is in the cache. */
	private checkout(name: string, repository: Repository, revision: string): Promise<Checkout> {
		const key = `${repository.id}#${revision}`;
		let checkout = this.checkouts.get(key);
		if (!checkout) {
			checkout = this.load(repository, revision).catch(error => {
				this.checkouts.delete(key);
				throw new CliError(
					ErrorCode.SourceDownloadFailed,
					`Failed to download commit "${revision}" of ${repository.url} for dependency "${name}".`,
					error
				);
			});
			this.checkouts.set(key, checkout);
		}
		return checkout;
	}

	private async load({ url, id }: Repository, revision: string): Promise<Checkout> {
		const getFolder = (commit: string) => join(this.cache, `${id}-${commit}`);
		if (COMMIT.test(revision)) {
			const dir = getFolder(revision);
			if (await pathExists(dir)) return { commit: revision, dir };
		}

		const file = await tmpFile({ dir: this.cache, prefix: `.${process.pid}-` });
		try {
			await download(`${url}/archive/${revision}.zip`, file);

			const commit = await readArchiveCommit(file);
			if (!COMMIT.test(commit) || !commit.startsWith(revision)) {
				throw new Error("The downloaded archive is not the one of this commit.");
			}
			const dir = getFolder(commit);
			await extractOnce(file, dir, {
				isExtracted: pathExists,
				// All the files are in a folder with the name of the repository
				unzip: { strip: 1, filter: isSafe }
			});
			return { commit, dir };
		} finally {
			await rm(file, { force: true }).catch(() => {});
		}
	}
}

/** The commit of an archive is its comment, which is at the end of the file. */
async function readArchiveCommit(file: string): Promise<string> {
	const handle = await open(file);
	try {
		const { size } = await handle.stat();
		const buffer = Buffer.alloc(40);
		const { bytesRead } = await handle.read(buffer, 0, 40, Math.max(0, size - 40));
		return buffer.toString("latin1", 0, bytesRead);
	} finally {
		await handle.close();
	}
}

/** Links are left out, since they can lead out of the package. */
function isSafe({ path, type }: UnzipFile): boolean {
	if (/^([\\/]|[a-z]:)|(^|[\\/])\.\.([\\/]|$)/i.test(path)) {
		throw new Error(`The path "${path}" in the archive is not allowed.`);
	}
	return type === "file" || type === "directory";
}

function getRepository({ name, git }: GitDependency): Repository {
	const url = normalizeGitUrl(git);
	const match = GITHUB.exec(url);
	if (!match) {
		throw new CliError(
			ErrorCode.SourceUnsupported,
			dedent`
        The repository of dependency "${name}" is not supported (${git}).

        Only addresses such as https://github.com/owner/repository are supported.
      `
		);
	}
	const [, owner, repository] = match;
	return { url, id: `${owner}--${repository}`.toLowerCase() };
}

async function getCommit(
	name: string,
	{ url }: Repository,
	ref: { branch?: string; tag?: string }
): Promise<string> {
	let commit;
	try {
		commit = await findCommit(url, ref);
	} catch (error: any) {
		// GitHub asks for a password when a repository does not exist
		if ([401, 403, 404].includes(error?.data?.statusCode)) {
			throw new CliError(
				ErrorCode.DependencyNotFound,
				`The repository of dependency "${name}" is not found or is private (${url}).`
			);
		}
		throw new CliError(
			ErrorCode.SourceDownloadFailed,
			`Failed to reach ${url} for dependency "${name}".`,
			error
		);
	}
	if (!commit) {
		const missing = ref.tag ? `tag "${ref.tag}"` : `branch "${ref.branch}"`;
		throw new CliError(
			ErrorCode.DependencyNotFound,
			`The ${missing} of dependency "${name}" is not found in ${url}.`
		);
	}
	return commit;
}

async function loadPackage(dependency: GitDependency, root: string): Promise<Manifest> {
	const { name, git, directory } = dependency;
	let manifest: Manifest;
	try {
		manifest = await loadManifest(directory ? join(root, directory) : root);
	} catch (error) {
		if (!(error instanceof CliError) || error.code !== ErrorCode.ManifestNotFound) throw error;
		const place = directory ? `in "${directory}" of ${git}` : `in ${git}`;
		throw new CliError(
			ErrorCode.DependencyNotFound,
			`No vbaproject.toml found ${place} for dependency "${name}".`
		);
	}

	if (manifest.name !== name) {
		throw new CliError(
			ErrorCode.DependencyNotFound,
			`The package in ${git} is named "${manifest.name}", not "${name}". Use this name for the dependency.`
		);
	}
	const local = manifest.dependencies.find(isPathDependency);
	if (local) {
		throw new CliError(
			ErrorCode.SourceUnsupported,
			`Dependency "${name}" depends on "${local.name}" with a path, which is not supported in a git dependency.`
		);
	}
	await checkPaths(manifest, root, git);
	return manifest;
}

/** A downloaded package must not add other files of the computer to a build. */
async function checkPaths(manifest: Manifest, root: string, git: string): Promise<void> {
	const check = (path: string) => {
		const fromRoot = relative(root, path);
		if (!/^\.\.(\/|$)/.test(fromRoot) && !isAbsolute(fromRoot)) return;
		throw new CliError(
			ErrorCode.SourceUnsupported,
			`Dependency "${manifest.name}" uses a file that is out of its repository ${git} (${path}).`
		);
	};

	for (const { path } of manifest.declarations ?? []) check(path);
	for (const { path, binary } of manifest.src) {
		check(path);
		if (binary) check(binary);
		// The build reports a missing file
		if (binary || extname(path) !== ".frm" || !(await pathExists(path))) continue;
		const companion = findBinaryPath(await readFile(path));
		if (companion) check(join(dirname(path), companion));
	}
}
