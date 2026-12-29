import { jest } from "@jest/globals";
import { ErrorCode } from "../../errors";
import { parseCliArgs } from "../parse-args";

// Never initialize a real project (or launch Excel) if an argument is accepted
await jest.unstable_mockModule("../../actions/init-project", () => ({ initProject: jest.fn() }));

const { default: initCommand } = await import("../vbapm-init");

async function initError(...argv: string[]) {
	return await initCommand(parseCliArgs(argv)).then(
		() => {
			throw new Error("Expected init to reject");
		},
		error => error
	);
}

test.each([
	[["--target", "xlsx", "--background", "My Book.xlsx"], 'Did you mean --from "My Book.xlsx"?'],
	[["--package", "Book.XLSM"], 'Did you mean --from "Book.XLSM"?'],
	[["--from", "My", "Book.xlsm"], 'Did you mean --from "My Book.xlsm"?'],
	[["Book.xlsb"], "use --from with a supported type (.xlsx, .xlsm, .xlam)"],
	[["xlsm"], "Did you mean --target xlsm?"],
	[["--target", "xlsm", "calculations"], 'Did you mean --name "calculations"?']
])("rejects positional arguments: %j", async (argv, suggestion) => {
	const error = await initError(...argv);

	expect(error.code).toBe(ErrorCode.InitUnexpectedArgument);
	expect(error.message).toContain("Positional arguments aren't supported");
	expect(error.message).toContain(suggestion);
});

test("omits the suggestion when no option matches", async () => {
	const error = await initError("--from", "Book.xlsm", "extra");

	expect(error.message).toContain("Positional arguments aren't supported");
	expect(error.message).not.toContain("Did you mean");
});
