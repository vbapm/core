import { loadFromProject } from "../build";
import { reportCodeProblems } from "../build/report-code-problems";
import { env } from "../env";
import { CliError, ErrorCode } from "../errors";
import { Message } from "../messages";
import { fetchDependencies, loadProject } from "../project";
import { getTarget } from "../targets";
import { BuildOptions, requireTarget } from "../targets/build-target";

export type CheckBuildOptions = Pick<BuildOptions, "release" | "target">;

/**
 * Check the code that a build would use, without Excel and without writing the target or the
 * lockfile.
 *
 * @throws {CliError} If the code has a problem or cannot be checked.
 */
export async function checkBuild(options: CheckBuildOptions = {}): Promise<void> {
	env.reporter.log(Message.BuildProjectLoading, `[1/2] Loading project...`);

	const project = await loadProject();
	const { target, blankTarget } = getTarget(project, options.target);
	if (!blankTarget) await requireTarget(target);
	const dependencies = await fetchDependencies(project);

	env.reporter.log(
		Message.BuildChecking,
		`\n[2/2] Checking the code of "${project.manifest.name}"...\n`
	);
	const graph = await loadFromProject(project, dependencies, options);
	const { isValid, isComplete } = await reportCodeProblems(
		project,
		dependencies,
		graph,
		blankTarget ? undefined : target
	);
	if (!isComplete) {
		throw new CliError(
			ErrorCode.BuildCheckFailed,
			`The files of "${project.manifest.name}" could not be checked together, so some problems may be missing. ` +
				"Use --debug=check to see the reason."
		);
	}
	if (!isValid) {
		throw new CliError(
			ErrorCode.BuildCheckFailed,
			`The check of "${project.manifest.name}" failed. See the warnings above.`
		);
	}
	env.reporter.log(Message.BuildChecked, "No problems found.");
}
