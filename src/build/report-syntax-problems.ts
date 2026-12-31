import { yellowBright } from "@timhall/ansi-colors";
import { env } from "../env";
import { Message } from "../messages";
import { Project } from "../project";
import { relative } from "../utils/path";
import { checkSyntax } from "../vba/syntax";
import { BuildGraph } from "./build-graph";

const debug = env.debug("vbapm:syntax");

const MAX_LISTED_PROBLEMS = 20;

/**
 * Show a warning for the syntax errors in the source files. They never stop the build, and
 * neither does a failure of the check itself.
 */
export function reportSyntaxProblems(
	project: Project,
	graph: BuildGraph,
	check: typeof checkSyntax = checkSyntax
): void {
	const start = performance.now();
	const problems: string[] = [];
	const unchecked: string[] = [];
	for (const component of graph.components) {
		const path = component.details.path;
		const file = path ? relative(project.paths.dir, path).replace(/\\/g, "/") : component.filename;
		const dependency = graph.fromDependencies.components.get(component);
		const owner = dependency ? ` (from "${dependency}")` : "";
		try {
			for (const { column, line, message } of check(component.code)) {
				problems.push(`  ${file}:${line}:${column}${owner}: ${message}`);
			}
		} catch (error) {
			debug(`failed to check ${file}`, error);
			unchecked.push(`  ${file}`);
		}
	}
	debug(`${graph.components.length} components in ${(performance.now() - start).toFixed(1)} ms`);

	if (problems.length > 0) {
		warn(Message.SyntaxProblems, "These source files contain syntax errors:", problems);
	}
	if (unchecked.length > 0) {
		warn(Message.SyntaxUnchecked, "The syntax of these files could not be checked:", unchecked);
	}
}

function warn(message: Message, intro: string, lines: string[]): void {
	const listed = lines.slice(0, MAX_LISTED_PROBLEMS);
	const rest = lines.length - listed.length;
	if (rest > 0) listed.push(`  and ${rest} more`);
	env.reporter.log(message, yellowBright(`WARN: ${intro}\n\n${listed.join("\n")}\n`));
}
