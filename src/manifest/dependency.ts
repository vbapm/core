import { manifestOk } from "../errors";
import { has } from "../utils/has";
import { isString } from "../utils/is";
import { join, relative, trailing } from "../utils/path";
import { Version } from "./version";

/*
  # Dependency

  Three types of dependencies: registry, path, and git

  - registry: version | { version, registry? }

    Registry (default = "vba-blocks"):
    index + packages are loading in config and used for resolve and fetching

  - path: path
  - git: { git, branch?, tag?, rev? | commit?, directory? }

    Where git is the address of a GitHub repository. Without branch, tag or rev,
    its default branch is used. The package is in directory, or at the root.
    commit is another name of rev
*/

export interface DependencyDetails {
	name: string;
	version?: Version;
}

export interface RegistryDependency extends DependencyDetails {
	registry: string;
	version: Version;
}

export interface PathDependency extends DependencyDetails {
	path: string;
}

export interface GitDependency extends DependencyDetails {
	git: string;
	tag?: string;
	branch?: string;
	rev?: string;
	/** Set if the manifest has `commit` instead of `rev`, to write it in the same way. */
	revKey?: "commit";
	/** Folder of the package in the repository. */
	directory?: string;
}

/** The branch that a locked dependency has when its manifest has no branch, tag or rev. */
export const DEFAULT_BRANCH = "HEAD";

export type Dependency = RegistryDependency | PathDependency | GitDependency;

const EXAMPLE = `Example vbaproject.toml:

  [dependencies]
  a = "^1.0.0"
  b = { version = "^0.1.0" }
  c = { path = "packages/c" }
  d = { git = "https://github.com/author/d" }
  e = { git = "https://github.com/author/e", branch = "next" }
  f = { git = "https://github.com/author/f", tag = "v1.0.0" }
  g = { git = "https://github.com/author/g", rev = "a1b2c3d4" }
  h = { git = "https://github.com/author/packages", tag = "v1.0.0", directory = "h" }

  [dependencies.i]
  version = "^2.0.0"`;

export function parseDependencies(value: any, dir: string): Dependency[] {
	return Object.entries(value).map(([name, value]) => parseDependency(name, value, dir));
}

export function parseDependency(name: string, value: Version | any, dir: string): Dependency {
	if (isString(value)) value = { version: value };

	let {
		registry = "vba-blocks",
		version,
		path,
		git,
		tag,
		branch,
		rev,
		commit,
		directory
	}: {
		registry?: string;
		version?: string;
		path?: string;
		git?: string;
		tag?: string;
		branch?: string;
		rev?: string;
		commit?: string;
		directory?: string;
	} = value;

	manifestOk(
		version || path || git,
		`Invalid dependency <${name}>, no version, path, or git specified. \n\n${EXAMPLE}`
	);

	if (version) {
		return { name, registry, version };
	} else if (path) {
		return { name, path: trailing(join(dir, path)) };
	} else {
		for (const [key, value] of Object.entries({ git, branch, tag, rev, commit })) {
			manifestOk(
				value === undefined || isString(value),
				`Invalid dependency <${name}>, ${key} must be text in quotes. \n\n${EXAMPLE}`
			);
		}
		manifestOk(
			[branch, tag, rev, commit].filter(Boolean).length <= 1,
			`Invalid dependency <${name}>, only one of branch, tag and rev (or commit) can be used. \n\n${EXAMPLE}`
		);
		const revision = rev || commit;
		manifestOk(
			!revision || /^[0-9a-f]{7,40}$/i.test(revision),
			`Invalid dependency <${name}>, ${commit ? "commit" : "rev"} must be a commit with at least 7 characters. \n\n${EXAMPLE}`
		);
		if (directory !== undefined) {
			const isInside =
				isString(directory) &&
				/[^./\\]/.test(directory) &&
				!/^([\\/]|[a-z]:)|(^|[\\/])\.\.([\\/]|$)/i.test(directory);
			manifestOk(
				isInside,
				`Invalid dependency <${name}>, directory must be a folder of the repository. \n\n${EXAMPLE}`
			);
			directory = join(directory).replace(/\/$/, "");
		}

		return {
			name,
			git: git!,
			...(branch && { branch }),
			...(tag && { tag }),
			...(revision && { rev: revision }),
			...(commit && { revKey: "commit" as const }),
			...(directory && { directory })
		};
	}
}

export function isRegistryDependency(dependency: Dependency): dependency is RegistryDependency {
	return has(dependency, "registry");
}

export function isPathDependency(dependency: Dependency): dependency is PathDependency {
	return has(dependency, "path");
}

export function isGitDependency(dependency: Dependency): dependency is GitDependency {
	return has(dependency, "git");
}

export function formatDependencies(dependencies: Dependency[], dir: string): object {
	const value: { [name: string]: any } = {};
	dependencies.forEach(dependency => {
		if (isRegistryDependency(dependency)) {
			const { name, registry, version } = dependency;
			value[name] = registry !== "vba-blocks" ? { version, registry } : version;
		} else if (isPathDependency(dependency)) {
			let { name, path } = dependency;
			path = relative(dir, path);

			value[name] = { path };
		} else {
			const { name, rev, revKey = "rev", ...details } = dependency;
			value[name] = { ...details, ...(rev && { [revKey]: rev }) };
		}
	});

	return value;
}

/** The same address for all the ways to write it in a manifest. */
export function normalizeGitUrl(value: string): string {
	let end = value.length;
	while (value[end - 1] === "/") end--;
	return value.slice(0, end).replace(/\.git$/i, "");
}

/**
 * Whether a dependency in a manifest can use a commit of the lockfile.
 *
 * @param locked - It has the commit in `rev`, next to the branch or the tag that it comes from.
 */
export function isSameGitDependency(current: GitDependency, locked: GitDependency): boolean {
	const { tag, rev } = current;
	const branch = tag || rev ? current.branch : (current.branch ?? DEFAULT_BRANCH);
	return (
		normalizeGitUrl(current.git).toLowerCase() === normalizeGitUrl(locked.git).toLowerCase() &&
		current.directory === locked.directory &&
		(!tag || tag === locked.tag) &&
		(!branch || branch === locked.branch) &&
		(!rev || !!locked.rev?.startsWith(rev.toLowerCase()))
	);
}
