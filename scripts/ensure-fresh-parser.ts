/**
 * Ensures the committed WebAssembly module of the VBA parser is up to date.
 *
 * Its record, `src/vba/vba_syntax.wasm.fresh.json`, has a hash of the Rust sources and one of the
 * module. Rust is only needed when one of them has changed.
 *
 * With `--force`, the module is always rebuilt. With `--check`, it is never rebuilt and the script fails
 * if it is not up to date.
 */
import { execFileSync } from "node:child_process";
import { join } from "node:path";
import { ROOT, checkFreshness, displayPath, writeFreshness } from "./freshness.ts";

const BUILD_EMOJI = "🦀";
const PREFIX = `[ensure-fresh-parser] ${BUILD_EMOJI}`;
const OUTPUT = join(ROOT, "src", "vba", "vba_syntax.wasm");
const METADATA = `${OUTPUT}.fresh.json`;

function hasRust(): boolean {
	try {
		// In this folder, it also installs the version in rust-toolchain.toml if it is missing
		execFileSync("cargo", ["--version"], { cwd: join(ROOT, "parser"), stdio: "ignore" });
		return true;
	} catch {
		return false;
	}
}

function main(): void {
	const result = process.argv.includes("--force")
		? { fresh: false, reason: "forced rebuild" }
		: checkFreshness(OUTPUT, METADATA, "parser");
	if (result.fresh) {
		console.log(`${PREFIX} ${displayPath(OUTPUT)} is up to date - skipping rebuild 🚀`);
		return;
	}

	if (process.argv.includes("--check")) {
		console.error(
			`${PREFIX} ${displayPath(OUTPUT)} is stale (${result.reason}). ` +
				"Run `pnpm run build:wasm` and commit the module with its record."
		);
		process.exit(1);
	}

	console.log(`${PREFIX} ${displayPath(OUTPUT)} is stale (${result.reason}) - rebuilding...`);
	if (!hasRust()) {
		console.error(
			`${PREFIX} Rust is needed to rebuild the module. Install it from https://rustup.rs, open a ` +
				"new terminal and run the command again."
		);
		process.exit(1);
	}
	try {
		execFileSync(process.execPath, [join(ROOT, "parser", "build-wasm.mjs"), OUTPUT], {
			cwd: ROOT,
			stdio: "inherit"
		});
	} catch {
		process.exit(1);
	}

	writeFreshness(METADATA, "parser", OUTPUT);
	console.log(`${PREFIX} ${displayPath(OUTPUT)} is fresh.`);
}

main();
