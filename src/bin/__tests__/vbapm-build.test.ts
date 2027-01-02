import { jest } from "@jest/globals";
import { ErrorCode } from "../../errors";
import { parseCliArgs } from "../parse-args";

// Stand in for the build, which needs Excel
await jest.unstable_mockModule("../../actions/build-project", () => ({ buildProject: jest.fn() }));
await jest.unstable_mockModule("../../actions/check-build", () => ({ checkBuild: jest.fn() }));

const { buildProject } = await import("../../actions/build-project");
const { checkBuild } = await import("../../actions/check-build");
const { default: buildCommand } = await import("../vbapm-build");

beforeEach(() => {
	jest.clearAllMocks();
	jest.spyOn(console, "log").mockImplementation(() => {});
});
afterEach(() => jest.restoreAllMocks());

test("--check does not build", async () => {
	await buildCommand(parseCliArgs(["--check", "--target", "xlsm", "--release"]));
	expect(checkBuild).toHaveBeenCalledWith({ target: "xlsm", release: true });
	expect(buildProject).not.toHaveBeenCalled();
});

test.each(["--open", "--vba-only"])("--check cannot be used with %s", async option => {
	await expect(buildCommand(parseCliArgs(["--check", option]))).rejects.toMatchObject({
		code: ErrorCode.BuildOptionsConflict
	});
	expect(checkBuild).not.toHaveBeenCalled();
});
