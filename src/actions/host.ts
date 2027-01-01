import { env } from "../env";
import { CliError, ErrorCode } from "../errors";
import { pathExists } from "../utils/fs";
import { join } from "../utils/path";
import { runPowerShell } from "../utils/powershell";

export type HostCloseScope = "all" | "visible" | "invisible" | "addin";

export async function runHostCommand(closeScope?: HostCloseScope, force = false): Promise<string> {
	if (!env.isWindows) {
		throw new CliError(
			ErrorCode.HostUnsupportedPlatform,
			"The host command is only supported on Windows."
		);
	}

	const script = join(env.scripts, "host.ps1");
	if (!(await pathExists(script))) {
		throw new CliError(ErrorCode.RunScriptNotFound, `Host script not found at "${script}".`);
	}

	const action = closeScope ? `close-${closeScope}` : "list";
	try {
		return await runPowerShell(script, ["-Action", action, ...(force ? ["-Force"] : [])]);
	} catch (error: any) {
		throw new CliError(ErrorCode.HostCommandFailed, error.message, error);
	}
}
