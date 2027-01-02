import { spawn } from "child_process";

/**
 * Run a PowerShell script and give what it writes.
 *
 * @throws {Error} With the message of the script if it fails.
 */
export function runPowerShell(script: string, args: string[]): Promise<string> {
	return new Promise((resolve, reject) => {
		const child = spawn(
			"powershell.exe",
			["-NoProfile", "-ExecutionPolicy", "Bypass", "-File", script, ...args],
			{ windowsHide: true, stdio: ["ignore", "pipe", "pipe"] }
		);

		let stdout = "";
		let stderr = "";

		child.stdout?.on("data", data => {
			stdout += data.toString();
		});
		child.stderr?.on("data", data => {
			stderr += data.toString();
		});

		child.on("error", reject);
		child.on("close", code => {
			if (code === 0) {
				resolve(stdout.trim());
				return;
			}
			reject(new Error(stderr.trim() || stdout.trim() || `PowerShell exited with code ${code}.`));
		});
	});
}
