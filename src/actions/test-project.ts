import { env } from "../env";
import { runMacro } from "./run-macro";

export interface TestOptions {
	target?: string;
	args: string[];
	background?: boolean;
}

export async function testProject(options: TestOptions) {
	const { target, args, background } = options;
	const macro = "Tests.Run";
	const stdout = env.isWindows ? "CON" : "/dev/stdout";

	await runMacro({ target, macro, args: [stdout, ...args], background });
}
