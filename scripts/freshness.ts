import { createHash } from "node:crypto";
import { existsSync, mkdirSync, readFileSync, readdirSync, writeFileSync } from "node:fs";
import { dirname, join, relative, resolve } from "node:path";

export const ROOT = resolve(process.cwd());
const SCHEMA_VERSION = 1;
const ALGORITHM = "sha256";

const INPUT_ROOTS = ["addins", "scripts/bootstrap", "lib"];
const ADDIN_INPUT_ROOTS = ["addins"];
/** What the WebAssembly module is built from, without the tests and the examples. */
const PARSER_INPUT_ROOTS = ["vba-check", "vba-syntax", "vba-syntax-wasm"].map(
	crate => `parser/${crate}/src`
);
const PARSER_EXTRA_INPUTS = [
	"parser/Cargo.lock",
	"parser/Cargo.toml",
	"parser/build-wasm.mjs",
	"parser/rust-toolchain.toml",
	"parser/vba-check/Cargo.toml",
	"parser/vba-syntax/Cargo.toml",
	"parser/vba-syntax-wasm/Cargo.toml"
];
const EXTRA_INPUTS = ["package.json", "pnpm-lock.yaml", "rolldown.config.mjs"];
const SCRIPT_INPUTS = [
	"scripts/build-addins.js",
	"scripts/ensure-fresh-addin.ts",
	"scripts/ensure-fresh-bootstrap.ts",
	"scripts/ensure-fresh-build.ts",
	"scripts/ensure-fresh-lib.ts",
	"scripts/freshness.ts"
];
const REQUIRED_LIB_OUTPUTS = ["lib/vbapm.js", "lib/index.js"];
const EXCLUDED_ROOTS = ["addins/build", "scripts/bootstrap/build"];
type FingerprintScope = "all" | "addin" | "parser";

function normalizeRepoPath(file: string): string {
	return relative(ROOT, resolve(file)).replace(/\\/g, "/");
}

function isExcluded(file: string): boolean {
	const path = normalizeRepoPath(file);
	return EXCLUDED_ROOTS.some(root => path === root || path.startsWith(`${root}/`));
}

function walk(dir: string, files: string[] = []): string[] {
	if (!existsSync(dir)) return files;

	let entries: Array<{ name: string; isDirectory: () => boolean; isFile: () => boolean }>;
	try {
		entries = readdirSync(dir, { withFileTypes: true }) as typeof entries;
		entries.sort((left, right) => (left.name < right.name ? -1 : left.name > right.name ? 1 : 0));
	} catch {
		return files;
	}

	for (const entry of entries) {
		const full = join(dir, entry.name);
		if (entry.isDirectory()) {
			if (!isExcluded(full)) walk(full, files);
		} else if (entry.isFile() && !isExcluded(full)) {
			files.push(full);
		}
	}

	return files;
}

function getFingerprintInputs(scope: FingerprintScope = "all"): string[] {
	const paths: string[] = [];
	const inputRoots = { all: INPUT_ROOTS, addin: ADDIN_INPUT_ROOTS, parser: PARSER_INPUT_ROOTS }[
		scope
	];
	const extraInputs = { all: EXTRA_INPUTS, addin: [], parser: PARSER_EXTRA_INPUTS }[scope];
	const scriptInputs = scope === "all" ? SCRIPT_INPUTS : [];
	const requiredLibOutputs = scope === "all" ? REQUIRED_LIB_OUTPUTS : [];

	for (const root of inputRoots) {
		walk(join(ROOT, root), paths);
	}
	for (const input of extraInputs) {
		paths.push(join(ROOT, input));
	}
	for (const input of scriptInputs) {
		paths.push(join(ROOT, input));
	}
	for (const output of requiredLibOutputs) {
		paths.push(join(ROOT, output));
	}

	return sortPaths(paths);
}

function sortPaths(paths: string[]): string[] {
	const unique = [...new Set(paths)];
	return unique.sort((left, right) => {
		const leftPath = normalizeRepoPath(left);
		const rightPath = normalizeRepoPath(right);
		return leftPath < rightPath ? -1 : leftPath > rightPath ? 1 : 0;
	});
}

function computeFingerprint(inputPaths: string[] = getFingerprintInputs()): string {
	const hash = createHash(ALGORITHM);

	for (const input of sortPaths(inputPaths)) {
		const full = resolve(input);
		const path = normalizeRepoPath(full);
		hash.update(`path:${path}\0`);

		if (!existsSync(full)) {
			hash.update("missing\0");
			continue;
		}

		const data = readFileSync(full);
		hash.update(`length:${data.length}\0`);
		hash.update(data);
		hash.update("\0");
	}

	return `${ALGORITHM}-${hash.digest("hex")}`;
}

function hashFile(file: string): string {
	return `${ALGORITHM}-${createHash(ALGORITHM).update(readFileSync(file)).digest("hex")}`;
}

function createFreshnessRecord(scope: FingerprintScope = "all") {
	const inputPaths = getFingerprintInputs(scope);

	return {
		schemaVersion: SCHEMA_VERSION,
		algorithm: ALGORITHM,
		fingerprint: computeFingerprint(inputPaths),
		inputs: inputPaths.map(normalizeRepoPath)
	};
}

function displayPath(file: string): string {
	return normalizeRepoPath(file);
}

function readFreshnessRecord(file: string) {
	try {
		return JSON.parse(readFileSync(file, "utf8"));
	} catch {
		return null;
	}
}

function checkFreshness(
	output: string,
	metadata: string,
	scope: FingerprintScope = "all"
): { fresh: boolean; reason: string } {
	if (!existsSync(output)) {
		return { fresh: false, reason: `missing build output: ${displayPath(output)}` };
	}
	if (!existsSync(metadata)) {
		return { fresh: false, reason: `missing freshness record: ${displayPath(metadata)}` };
	}

	const record = readFreshnessRecord(metadata);
	if (
		!record ||
		record.schemaVersion !== SCHEMA_VERSION ||
		record.algorithm !== ALGORITHM ||
		typeof record.fingerprint !== "string" ||
		!Array.isArray(record.inputs) ||
		// The module of the parser is committed, so it can change without its record
		(scope === "parser" && typeof record.output !== "string")
	) {
		return { fresh: false, reason: `invalid freshness record: ${displayPath(metadata)}` };
	}

	const current = createFreshnessRecord(scope);
	if (
		record.fingerprint !== current.fingerprint ||
		record.inputs.join("\n") !== current.inputs.join("\n")
	) {
		return { fresh: false, reason: `source fingerprint changed for ${displayPath(output)}` };
	}

	if (record.output !== undefined && record.output !== hashFile(output)) {
		return { fresh: false, reason: `${displayPath(output)} is not the recorded build` };
	}

	return { fresh: true, reason: "" };
}

/**
 * @param output - Output to recognize later by its content. It is for an output that is committed, which
 *   can change without its record.
 */
function writeFreshness(metadata: string, scope: FingerprintScope = "all", output?: string) {
	const record = {
		...createFreshnessRecord(scope),
		...(output === undefined ? {} : { output: hashFile(output) })
	};
	mkdirSync(dirname(metadata), { recursive: true });
	writeFileSync(metadata, `${JSON.stringify(record, null, 2)}\n`, "utf8");
	return record;
}

export {
	checkFreshness,
	computeFingerprint,
	createFreshnessRecord,
	displayPath,
	getFingerprintInputs,
	writeFreshness
};
