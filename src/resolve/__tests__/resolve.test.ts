import { setupWorkspace, reset } from "../../../tests/__helpers__/project";
import { standard, complex, needsSat, unresolvable } from "../../../tests/__fixtures__";
import { Config } from "../../config";
import { GitDependency } from "../../manifest/dependency";
import { Workspace } from "../../professional/workspace";
import { Registration } from "../../sources/registration";
import { CliError, ErrorCode } from "../../errors";
import resolve from "../";

afterAll(reset);

test("solves standard tree", async () => {
	const { config, workspace } = await setupWorkspace(standard);
	const solution = await resolve(config, workspace);
	expect(solution).toMatchSnapshot();
});

test("solves complex tree", async () => {
	const { config, workspace } = await setupWorkspace(complex);
	const solution = await resolve(config, workspace);
	expect(solution).toMatchSnapshot();
});

test("solves needs-sat tree", async () => {
	const { config, workspace } = await setupWorkspace(needsSat);
	const solution = await resolve(config, workspace);
	expect(solution).toMatchSnapshot();
});

test("fails to solve unresolvable tree", async () => {
	const { config, workspace } = await setupWorkspace(unresolvable);
	await expect(resolve(config, workspace)).rejects.toMatchSnapshot();
});

describe("git dependencies", () => {
	const git = "https://github.com/a/b";
	const registration = (rev: string): Registration => ({
		id: "b@1.0.0",
		name: "b",
		version: "1.0.0",
		source: `git+${git}#branch=main&rev=${rev}`,
		dependencies: []
	});
	const OLD = "1".repeat(40);
	const NEW = "2".repeat(40);
	const find = (branch: string, get: () => Registration[]) => {
		const dependency: GitDependency = { name: "b", git, branch };
		const workspace = { root: { dependencies: [dependency], devDependencies: [] } };
		const config = { sources: { git: { resolve: get } } };
		return resolve(config as any as Config, workspace as any as Workspace, [registration(OLD)]);
	};

	test("keeps the locked commit until the reference changes", async () => {
		expect(await find("main", () => [registration(NEW)])).toEqual([registration(OLD)]);
		expect(await find("next", () => [registration(NEW)])).toEqual([registration(NEW)]);
	});

	test("shows why a package cannot be found", async () => {
		const error = new CliError(ErrorCode.DependencyNotFound, "The repository is private");
		const get = () => {
			throw error;
		};
		await expect(find("next", get)).rejects.toBe(error);
	});
});
