// Builds the WebAssembly module: node parser/build-wasm.mjs <output.wasm>
// The module must have the same bytes on all systems, since CI compares it with the committed one

import { execFileSync } from "node:child_process";
import { copyFileSync, readdirSync, readFileSync } from "node:fs";
import { homedir } from "node:os";
import { join } from "node:path";
import { fileURLToPath } from "node:url";

const target = "wasm32-unknown-unknown";
const folder = fileURLToPath(new URL(".", import.meta.url));
const output = process.argv[2];
if (!output) throw new Error("The path of the output is missing");

// Panic messages contain the paths of the source files, which must not name this computer
const flags = [`--remap-path-prefix=${homedir()}=~`, `--remap-path-prefix=${folder}=/`];
// They also contain paths such as `vba-check\src\lib.rs` on Windows, with other separators than elsewhere.
// The last separator of the new path decides the one before the name of the file
for (const crate of ["vba-check", "vba-syntax", "vba-syntax-wasm"]) {
	const source = join(crate, "src");
	const folders = readdirSync(join(folder, source), { recursive: true, withFileTypes: true })
		.filter(entry => entry.isDirectory())
		.map(entry => join(entry.parentPath, entry.name).slice(folder.length));
	for (const path of [source, ...folders]) {
		flags.push(`--remap-path-prefix=${path}=${path.replaceAll("\\", "/")}/`);
	}
}
execFileSync(
	"cargo",
	["build", "--locked", "--profile", "wasm", "--target", target, "-p", "vba-syntax-wasm"],
	{
		cwd: folder,
		stdio: "inherit",
		env: { ...process.env, CARGO_ENCODED_RUSTFLAGS: flags.join("\x1f") }
	}
);
const built = `${folder}target/${target}/wasm/vba_syntax_wasm.wasm`;
const content = readFileSync(built).toString("latin1");
if (content.includes(homedir()) || content.includes(folder)) {
	throw new Error("The module contains a path of this computer");
}

// The same as src/vba/check-project.ts, for a module named M
const { exports } = new WebAssembly.Instance(new WebAssembly.Module(readFileSync(built)));
const number = value => [value, 0, 0, 0];
const text = value => [...number(value.length), ...new TextEncoder().encode(value)];
// Not for a Mac, not all modules known, no name, no libraries and one file
const surroundings = [number(0), number(0), text(""), number(0), number(1)];
const file = [number(0), text("M"), text("Sub A()\n  x = (1\nEnd Sub")];
const project = new Uint8Array([surroundings, file].flat(2));
// Before reading `buffer`, which is replaced when the memory grows
const input = exports.input(project.length);
new Uint8Array(exports.memory.buffer, input, project.length).set(project);
const length = exports.check();
const result = new TextDecoder().decode(
	new Uint8Array(exports.memory.buffer, exports.output(), length)
);
const [mistake, ...others] = JSON.parse(result).files[0];
if (mistake?.line !== 2 || mistake.column !== 9 || others.length > 0) {
	throw new Error(`Unexpected result: ${result}`);
}

copyFileSync(built, output);
console.log(`${output}: ${Math.round(content.length / 1024)} kB`);
