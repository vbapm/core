import { mkdirSync, mkdtempSync, rmSync, writeFileSync } from "fs";
import * as iconv from "iconv-lite";
import { tmpdir } from "os";
import { empty, standardExport } from "../../../tests/__fixtures__";
import { reset, setup } from "../../../tests/__helpers__/project";
import { codepageToLabel, getSystemCodepage } from "../../build/encoding-sniffer";
import { readFile } from "../../utils/fs";
import { join } from "../../utils/path";
import { exportTarget } from "../export-target";

const system = codepageToLabel(getSystemCodepage());

describe("exportTarget source encoding", () => {
	let root: string;
	beforeEach(() => {
		root = mkdtempSync(join(tmpdir(), "vbapm-export-target-"));
	});
	afterEach(() => {
		reset();
		rmSync(root, { recursive: true, force: true });
	});

	test("declares UTF-8 on the first extract", async () => {
		const { project, dependencies } = await setup(empty);
		await exportTarget(project.manifest.target!, { project, dependencies }, standardExport, {
			vbaOnly: true
		});

		const toml = (await readFile(join(empty, "vbaproject.toml"))).toString();
		expect(toml.replace(/\r\n/g, "\n")).toContain(
			'\n\n[source]\nencoding = "utf-8"\n\n[source.files]\n'
		);
	});

	test("writes changed files in the encoding of the existing ones", async () => {
		const code = (name: string, comment: string) =>
			`Attribute VB_Name = "${name}"\r\n' ${comment}\r\nPublic Sub Run()\r\nEnd Sub\r\n`;
		mkdirSync(join(root, "src"));
		mkdirSync(join(root, "staging"));
		writeFileSync(
			join(root, "vbaproject.toml"),
			'[project]\nname = "x"\ntarget = "xlsm"\n\n[source.files]\nModules = "src/*.bas"\n'
		);
		writeFileSync(join(root, "src", "A.bas"), code("A", "é"), "utf8");
		writeFileSync(join(root, "src", "B.bas"), code("B", "é"), "utf8");
		for (const [name, comment] of [
			["A", "é"],
			["B", "é changed"],
			["C", "é new"]
		]) {
			const exported = Buffer.from(iconv.encode(code(name, comment), system));
			writeFileSync(join(root, "staging", `${name}.bas`), exported);
		}

		const { project, dependencies } = await setup(root);
		const staging = join(root, "staging");
		await exportTarget(project.manifest.target!, { project, dependencies }, staging, {
			vbaOnly: true
		});

		expect(project.manifest.srcProperties?.encoding).toBe("utf-8");
		expect((await readFile(join(root, "src", "B.bas"))).toString()).toContain("' é changed");
		expect((await readFile(join(root, "src", "C.bas"))).toString()).toContain("' é new");
	});
});
