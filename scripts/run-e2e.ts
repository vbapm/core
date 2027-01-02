/**
 * Runs an e2e suite while holding the machine-wide e2e lock.
 *
 * The lock is taken before the build check, because the build replaces `lib/`
 * and can drive Excel.
 *
 * Usage: node scripts/run-e2e.ts <mode> [jest arguments]
 */
import { spawn } from "node:child_process";
import { join, resolve } from "node:path";
import { fileURLToPath } from "node:url";
import { acquireE2ELock } from "./e2e-lock.ts";

interface Mode {
	env: Record<string, string>;
	config?: string;
	jestArgs?: string[];
	clearEvolution?: boolean;
}

const ROOT = resolve(fileURLToPath(new URL(".", import.meta.url)), "..");
const WAIT_MS = 10 * 60_000;
const BACKGROUND = { E2E_BACKGROUND: "1", E2E_IN_PROCESS: "1", VBA_PERSISTENT_SESSION: "1" };

const MODES: Record<string, Mode> = {
	background: { env: BACKGROUND },
	clean: { env: { ...BACKGROUND, E2E_CLEAN: "1" } },
	visible: { env: { E2E_BACKGROUND: "0" } },
	"in-process": { env: { E2E_BACKGROUND: "0", E2E_IN_PROCESS: "1" } },
	multilang: { env: { E2E_ML: "1" }, config: "multilang.config.mjs" },
	evolution: {
		env: { ...BACKGROUND, VBA_PERSISTENT_SESSION: "6", VBA_EVOLUTION: "1" },
		// --reporters takes a list, so it can't be last or it takes a forwarded test path too.
		jestArgs: [
			"--reporters=default",
			"--reporters=./scripts/evolution-jest-reporter.js",
			"--maxWorkers=6"
		],
		clearEvolution: true
	}
};

// spawn, not spawnSync: the event loop must stay free to answer waiting runs.
function run(command: string, args: string[], env: Record<string, string> = {}): Promise<number> {
	return new Promise((resolve, reject) => {
		const child = spawn(command, args, {
			cwd: ROOT,
			stdio: "inherit",
			env: { ...process.env, ...env }
		});
		child.on("error", reject);
		child.on("exit", code => resolve(code ?? 1));
	});
}

async function runSuite(mode: Mode, extraArgs: string[]): Promise<number> {
	const build = await run(process.execPath, [join(ROOT, "scripts/ensure-fresh-build.ts")]);
	if (build !== 0) return build;

	if (mode.clearEvolution) {
		const script = join(ROOT, "scripts/ps/Clear-ExcelRegistryEvolution.ps1");
		const clear = await run("powershell", [
			"-NoProfile",
			"-ExecutionPolicy",
			"Bypass",
			"-File",
			script
		]);
		if (clear !== 0) return clear;
	}

	return run(
		process.execPath,
		[
			join(ROOT, "node_modules/jest/bin/jest.js"),
			"--config",
			mode.config ?? "e2e.config.mjs",
			...(mode.jestArgs ?? ["--runInBand"]),
			...extraArgs
		],
		{ NODE_OPTIONS: "--experimental-vm-modules", ...mode.env }
	);
}

async function main(): Promise<number> {
	const [name = "", ...rest] = process.argv.slice(2);
	const mode = MODES[name];
	if (!mode) {
		console.error(`[e2e] unknown mode "${name}". Use one of: ${Object.keys(MODES).join(", ")}`);
		return 1;
	}

	const noWait = /^(1|true|yes)$/i.test(process.env.E2E_NO_WAIT || "");
	const release = await acquireE2ELock({
		label: `e2e ${name}`,
		timeoutMs: noWait ? 0 : WAIT_MS
	});

	// The child gets Ctrl+C too. Let it stop first so the lock outlives its cleanup.
	// Node's default handling comes back after this, so a second Ctrl+C quits at once.
	process.once("SIGINT", () => {
		console.log("[e2e] stopping, press Ctrl+C again to force quit");
	});

	try {
		// Drop the "--" that pnpm can forward with extra arguments.
		return await runSuite(mode, rest[0] === "--" ? rest.slice(1) : rest);
	} finally {
		release();
	}
}

try {
	process.exit(await main());
} catch (err: unknown) {
	console.error(`[e2e] ${err instanceof Error ? err.message : err}`);
	process.exit(1);
}
