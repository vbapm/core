import walk from "walk-sync";
import { isDeclarationPath } from "../manifest/declaration";
import {
	isPowerQueryPath,
	isPowerQuerySource,
	Source,
	sourcePathMatches
} from "../manifest/source";
import { join, relative } from "../utils/path";

/**
 * List the source files of a manifest section with the entry that applies to
 * each of them. An individual entry takes precedence over a wildcard. Power Query
 * files are left out, and the declaration files that match a wildcard too.
 */
export function expandManifestSources(sources: Source[], projectDir: string): Map<string, Source> {
	const paths = new Map<string, Source>();

	for (const source of sources) {
		if (isPowerQuerySource(source)) continue;

		if (!source.path.includes("*")) {
			if (!paths.has(source.path)) paths.set(source.path, source);
			continue;
		}

		const normalizedSourcePath = source.path.replace(/\\/g, "/");
		const normalizedBaseDir = projectDir.replace(/\\/g, "/");
		const pattern = normalizedSourcePath.startsWith(normalizedBaseDir)
			? relative(projectDir, source.path)
			: source.path;
		const matched = walk(projectDir, { globs: [pattern], directories: false });
		for (const file of matched) {
			if (isPowerQueryPath(file) || isDeclarationPath(file)) continue;

			const sourcePath = join(projectDir, file);
			const hasExactEntry = sources.some(
				entry => !entry.path.includes("*") && sourcePathMatches(entry.path, sourcePath, projectDir)
			);
			if (!hasExactEntry && !paths.has(sourcePath)) paths.set(sourcePath, source);
		}
	}

	return paths;
}
