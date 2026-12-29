import { jest } from "@jest/globals";
import { parseCliArgs } from "../parse-args";

// Stand in for Excel and for the user's settings (background = true)
await jest.unstable_mockModule("../../actions/init-project", () => ({ initProject: jest.fn() }));
await jest.unstable_mockModule("../../actions/run-macro", () => ({ runMacro: jest.fn() }));
await jest.unstable_mockModule("../../config", () => ({
	resolveBackgroundMode: jest.fn(async () => true)
}));

const { initProject } = await import("../../actions/init-project");
const { runMacro } = await import("../../actions/run-macro");
const { default: newCommand } = await import("../vbapm-new");
const { default: testCommand } = await import("../vbapm-test");

describe.each([
	["--background", true],
	["--background=false", false],
	[undefined, true] // from settings
])("with %s", (flag, background) => {
	const parse = (...argv: string[]) => parseCliArgs(flag ? [flag, ...argv] : argv);

	test("vba new resolves background mode", async () => {
		await newCommand(parse("background-option-test.xlsm"));

		expect(initProject).toHaveBeenLastCalledWith(
			expect.objectContaining({ name: "background-option-test", target: "xlsm", background })
		);
	});

	test("vba test resolves background mode", async () => {
		await testCommand(parse("--target", "xlsm", "filter"));

		const options = (runMacro as jest.Mock).mock.lastCall?.[0];
		expect(options).toMatchObject({ target: "xlsm", macro: "Tests.Run", background });
		expect((options as { args: string[] }).args.slice(1)).toEqual(["filter"]);
	});
});
