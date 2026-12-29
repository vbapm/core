import { loadFromProject } from "../load-from-project";
import { reset, setup } from "../../../tests/__helpers__/project";
import { dir } from "../../../tests/__fixtures__";
import { join } from "../../utils/path";
import { Target } from "../../manifest/target";
import { importTarget } from "../../targets/build-target";
import { readFileSync, writeFileSync, mkdirSync, rmSync } from "fs";
import dedent from "@timhall/dedent";
import * as iconv from "iconv-lite";
import jschardet from "jschardet";

afterEach(() => {
	reset();
	jest.restoreAllMocks();
});

describe("encoding validation", () => {
	const fixtureDir = join(dir, "projects", "encoding-test");

	// Fixture directory for encoding tests
	beforeAll(() => {
		mkdirSync(join(fixtureDir, "src"), { recursive: true });
		mkdirSync(join(fixtureDir, "targets"), { recursive: true });
	});

	// Clean up fixture directory after all tests
	afterAll(() => {
		rmSync(fixtureDir, { recursive: true, force: true });
	});

	test("ASCII-only source without encoding → builds fine", async () => {
		const toml = dedent`
		[package]
		name = "ascii-only"
		version = "1.0.0"
		authors = ["Test"]

		[src]
		Module1 = "src/Module1.bas"
		`;

		const srcPath = join(fixtureDir, "src", "Module1.bas");
		const manifestPath = join(fixtureDir, "vbaproject.toml");

		await writeFileSync(
			srcPath,
			'Attribute VB_Name = "Module1"\nPublic Sub Hello()\n  MsgBox "Hi"\nEnd Sub\n'
		);
		await writeFileSync(manifestPath, toml);

		const { project, dependencies } = await setup(fixtureDir);
		const graph = await loadFromProject(project, dependencies);
		expect(graph.components.length).toBe(1);
		expect(graph.components[0].code).toContain("Hello");
	});

	const nonAsciiSource = dedent`
		Attribute VB_Name = "Module1"
		' Déjà vu – naïve façade
		Public Sub Hello()
		  MsgBox "é"  ' café
		End Sub
	`;
	// Replace \n with \r\n for Windows-style line endings
	const nonAsciiSourceWindows = nonAsciiSource.replace(/\n/g, "\r\n");
	const utf16leSource = Buffer.from(nonAsciiSourceWindows, "utf16le");
	const explicitUtf16Cases = [
		["UTF-16 LE", "utf-16le", utf16leSource],
		["UTF-16 BE", "utf-16be", Buffer.from(utf16leSource).swap16()]
	] as const;

	// Array<[description, expected encoding, source buffer]>
	const certainBomCases: Array<[string, string, Buffer]> = [
		[
			"UTF-8 BOM",
			"utf-8",
			Buffer.concat([Buffer.from([0xef, 0xbb, 0xbf]), Buffer.from(nonAsciiSource, "utf8")])
		],
		// oxfmt-ignore
		[
			"UTF-16 LE BOM",
			"utf-16le",
			Buffer.concat([Buffer.from([0xff, 0xfe]), utf16leSource])
		],
		[
			"UTF-16 BE BOM",
			"utf-16be",
			Buffer.concat([Buffer.from([0xfe, 0xff]), Buffer.from(utf16leSource).swap16()])
		]
	];

	test.each(certainBomCases)(
		"non-ASCII %s without encoding uses certain %s detection",
		async (_name, expectedEncoding, sourceBuffer) => {
			const toml = dedent`
			[package]
			name = "non-ascii-no-enc"
			version = "1.0.0"
			authors = ["Test"]

			[src]
			Module1 = "src/Module1.bas"
			`;

			const srcPath = join(fixtureDir, "src", "Module1.bas");
			const manifestPath = join(fixtureDir, "vbaproject.toml");

			writeFileSync(srcPath, sourceBuffer);
			writeFileSync(manifestPath, toml);

			const detectAllSpy = jest.spyOn(jschardet, "detectAll");
			const { project, dependencies } = await setup(fixtureDir);
			// Attempting to load the project should throw due
			// to missing encoding from the manifest
			await expect(loadFromProject(project, dependencies)).rejects.toThrow(
				`encoding = "${expectedEncoding}"`
			);
			// Making sure that jschardet.detectAll was not called
			// since the encoding should be certain from the BOM
			expect(detectAllSpy).not.toHaveBeenCalled();
		}
	);

	test("non-ASCII UTF-8 source without BOM suggests UTF-8 without jschardet", async () => {
		const toml = dedent`
		[package]
		name = "non-ascii-utf8-no-bom"
		version = "1.0.0"
		authors = ["Test"]

		[src]
		Module1 = "src/Module1.bas"
		`;

		const srcPath = join(fixtureDir, "src", "Module1.bas");
		const manifestPath = join(fixtureDir, "vbaproject.toml");

		writeFileSync(srcPath, Buffer.from(nonAsciiSourceWindows, "utf8"));
		writeFileSync(manifestPath, toml);

		const detectAllSpy = jest.spyOn(jschardet, "detectAll");
		const { project, dependencies } = await setup(fixtureDir);
		await expect(loadFromProject(project, dependencies)).rejects.toThrow('encoding = "utf-8"');
		expect(detectAllSpy).not.toHaveBeenCalled();
	});

	test("non-ASCII without encoding → fails with jschardet suggestion", async () => {
		const toml = `\
[package]
name = "non-ascii-no-enc"
version = "1.0.0"
authors = ["Test"]

[src]
JapaneseExample = "src/Module1.bas"
`;

		const srcPath = join(fixtureDir, "src", "Module1.bas");
		const manifestPath = join(fixtureDir, "vbaproject.toml");
		const srcContent = readFileSync(
			join(dir, "multilingual", "cp932", "src", "JapaneseExample.bas")
		);
		writeFileSync(srcPath, srcContent);
		writeFileSync(manifestPath, toml);

		const { project, dependencies } = await setup(fixtureDir);
		await expect(loadFromProject(project, dependencies)).rejects.toThrow(
			/Suggested change:\s+\[source\]\s+encoding = "cp932"[\s\S]+Detection by jschardet/
		);
	});

	test.each(explicitUtf16Cases)(
		"BOM-less %s source with an explicit encoding is decoded correctly",
		async (_name, encoding, sourceBuffer) => {
			const toml = dedent`
			[package]
			name = "non-ascii-utf16"
			version = "1.0.0"
			authors = ["Test"]

			[source]
			encoding = "${encoding}"

			[src]
			Module1 = "src/Module1.bas"
			`;

			const srcPath = join(fixtureDir, "src", "Module1.bas");
			const manifestPath = join(fixtureDir, "vbaproject.toml");

			writeFileSync(srcPath, sourceBuffer);
			writeFileSync(manifestPath, toml);

			const { project, dependencies } = await setup(fixtureDir);
			const graph = await loadFromProject(project, dependencies);
			expect(graph.components[0].code).toContain("' Déjà vu – naïve façade");
			expect(graph.components[0].details.sourceEncoding).toBe(encoding);
		}
	);

	test("non-ASCII with encoding in [source] → builds fine", async () => {
		const toml = dedent`
		[package]
		name = "non-ascii-enc"
		version = "1.0.0"
		authors = ["Test"]

		[source]
		encoding = "cp1252"

		[src]
		Module1 = "src/Module1.bas"
		`;

		const srcPath = join(fixtureDir, "src", "Module1.bas");
		const manifestPath = join(fixtureDir, "vbaproject.toml");

		const srcContent =
			'Attribute VB_Name = "Module1"\n\' Déjà vu – naïve façade\nPublic Sub Hello()\n  MsgBox "é"  \' café\nEnd Sub\n';
		writeFileSync(srcPath, iconv.encode(srcContent, "cp1252"));
		writeFileSync(manifestPath, toml);

		const { project, dependencies } = await setup(fixtureDir);
		const graph = await loadFromProject(project, dependencies);
		expect(graph.components.length).toBe(1);
	});

	test("per-source encoding overrides project-level", async () => {
		const toml = dedent`
		[package]
		name = "per-source-enc"
		version = "1.0.0"
		authors = ["Test"]

		[source]
		encoding = "cp1252"

		[src]
		Module1 = { path = "src/Module1.bas", encoding = "cp932" }
		`;

		const srcPath = join(fixtureDir, "src", "Module1.bas");
		const manifestPath = join(fixtureDir, "vbaproject.toml");

		// Japanese characters (CP932)
		const srcContent =
			'Attribute VB_Name = "Module1"\n\' 日本語テスト\nPublic Sub Hello()\n  MsgBox "こんにちは"\nEnd Sub\n';
		writeFileSync(srcPath, iconv.encode(srcContent, "cp932"));
		writeFileSync(manifestPath, toml);

		const { project, dependencies } = await setup(fixtureDir);
		const graph = await loadFromProject(project, dependencies);
		expect(graph.components.length).toBe(1);
		expect(graph.components[0].details.sourceEncoding).toBe("cp932");
	});

	test("wildcard encoding overrides project-level encoding", async () => {
		const toml = `\
[package]
name = "wildcard-encoding"
version = "1.0.0"
authors = ["Test"]

[source]
encoding = "cp1252"

[src]
JapaneseExample = { path = "src/**/*.bas", encoding = "cp932" }
`;

		const srcPath = join(fixtureDir, "src", "Module1.bas");
		const manifestPath = join(fixtureDir, "vbaproject.toml");
		const srcContent = readFileSync(
			join(dir, "multilingual", "cp932", "src", "JapaneseExample.bas")
		);
		writeFileSync(srcPath, srcContent);
		writeFileSync(manifestPath, toml);

		const { project, dependencies } = await setup(fixtureDir);
		const graph = await loadFromProject(project, dependencies);
		expect(graph.components).toHaveLength(1);
		expect(graph.components[0].details.sourceEncoding).toBe("cp932");
		expect(graph.components[0].code).toContain("日本語");
	});

	test.each(["src/*.{bas,cls}", "src/*[0-9].bas"])(
		"wildcard encoding override matches glob pattern %s",
		async pattern => {
			const toml = `\
[package]
name = "glob-wildcard-encoding"
version = "1.0.0"
authors = ["Test"]

[source]
encoding = "cp1252"

[src]
Modules = { path = "${pattern}", encoding = "cp932" }
`;

			const srcPath = join(fixtureDir, "src", "Module1.bas");
			const manifestPath = join(fixtureDir, "vbaproject.toml");
			const srcContent = readFileSync(
				join(dir, "multilingual", "cp932", "src", "JapaneseExample.bas")
			);
			writeFileSync(srcPath, srcContent);
			writeFileSync(manifestPath, toml);

			const { project, dependencies } = await setup(fixtureDir);
			const graph = await loadFromProject(project, dependencies);
			expect(graph.components).toHaveLength(1);
			expect(graph.components[0].details.sourceEncoding).toBe("cp932");
			expect(graph.components[0].code).toContain("日本語");
		}
	);

	test("exact source encoding takes priority over a matching wildcard", async () => {
		const toml = `\
[package]
name = "exact-encoding"
version = "1.0.0"
authors = ["Test"]

[source]
encoding = "cp1252"

[src]
JapaneseExample = { path = "src/Module1.bas", encoding = "cp932" }
Modules = { path = "src/**/*.bas", encoding = "cp1251" }
`;

		const srcPath = join(fixtureDir, "src", "Module1.bas");
		const manifestPath = join(fixtureDir, "vbaproject.toml");
		const srcContent = readFileSync(
			join(dir, "multilingual", "cp932", "src", "JapaneseExample.bas")
		);
		writeFileSync(srcPath, srcContent);
		writeFileSync(manifestPath, toml);

		const { project, dependencies } = await setup(fixtureDir);
		const graph = await loadFromProject(project, dependencies);
		expect(graph.components).toHaveLength(1);
		expect(graph.components[0].details.sourceEncoding).toBe("cp932");
		expect(graph.components[0].code).toContain("日本語");
	});

	test.each([
		["[source]", 'encoding = "cp1525"', 'Module1 = "src/Module1.bas"', '[source] of "bad-enc"'],
		[
			"[source.files]",
			'encoding = "cp1252"',
			'Module1 = { path = "src/Module1.bas", encoding = "cp1525" }',
			'[source.files] "Module1" of "bad-enc"'
		],
		[
			"a wildcard matching no file",
			'encoding = "cp1252"',
			'Module1 = "src/Module1.bas"\nOther = { path = "other/**/*.bas", encoding = "cp1525" }',
			'[source.files] "Other" of "bad-enc"'
		],
		[
			"[dev-src]",
			'encoding = "cp1252"',
			'Module1 = "src/Module1.bas"\n\n[dev-src]\nTests = { path = "src/Tests.bas", encoding = "cp1525" }',
			'[dev-src] "Tests" of "bad-enc"'
		]
	])(
		"unsupported encoding label in %s → fails even for ASCII sources",
		async (_name, sourceEncoding, sourceEntry, location) => {
			const toml = dedent`
			[package]
			name = "bad-enc"
			version = "1.0.0"
			authors = ["Test"]

			[source]
			${sourceEncoding}

			[source.files]
			${sourceEntry}
			`;

			writeFileSync(
				join(fixtureDir, "src", "Module1.bas"),
				'Attribute VB_Name = "Module1"\r\nPublic Sub Hello()\r\nEnd Sub\r\n'
			);
			writeFileSync(join(fixtureDir, "vbaproject.toml"), toml);

			const { project, dependencies } = await setup(fixtureDir);
			await expect(loadFromProject(project, dependencies)).rejects.toThrow(
				`Unsupported encoding "cp1525" in ${location}`
			);
		}
	);

	test("unsupported target encoding label → fails", async () => {
		const { project, dependencies } = await setup(fixtureDir);
		const target: Target = {
			name: "bad-target",
			type: "xlsm",
			path: join(fixtureDir, "target"),
			filename: "bad-target.xlsm",
			encoding: "cp1525"
		};

		await expect(importTarget(target, { project, dependencies }, "unused.xlsm")).rejects.toThrow(
			'Unsupported encoding "cp1525" in target "bad-target"'
		);
	});
});
