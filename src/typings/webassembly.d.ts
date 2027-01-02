/** The part of WebAssembly that vbapm uses. TypeScript only declares it with the DOM. */
declare namespace WebAssembly {
	class Module {
		constructor(bytes: Uint8Array);
	}
	class Instance {
		constructor(module: Module);
		readonly exports: unknown;
	}
	interface Memory {
		readonly buffer: ArrayBuffer;
	}
	class RuntimeError extends Error {}
}
