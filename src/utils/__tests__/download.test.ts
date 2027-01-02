import { existsSync, mkdtempSync, readFileSync, rmSync } from "fs";
import { createServer, Server } from "http";
import { AddressInfo } from "net";
import { tmpdir } from "os";
import { download } from "../download";
import { join } from "../path";

let server: Server;
let url: string;
let dir: string;
beforeAll(async () => {
	dir = mkdtempSync(join(tmpdir(), "vbapm-download-"));
	server = createServer(({ url }, response) => {
		response.statusCode = url === "/file" ? 200 : 404;
		response.end(url === "/file" ? "content" : "Not Found");
	});
	await new Promise<void>(resolve => server.listen(0, "127.0.0.1", resolve));
	url = `http://127.0.0.1:${(server.address() as AddressInfo).port}`;
});
afterAll(() => {
	server.close();
	rmSync(dir, { recursive: true, force: true });
});

test("downloads a file", async () => {
	await download(`${url}/file`, join(dir, "file"));
	expect(readFileSync(join(dir, "file"), "utf8")).toBe("content");
});

test("does not save the page of an error", async () => {
	const file = join(dir, "missing");
	await expect(download(`${url}/missing`, file)).rejects.toThrow("404");
	expect(existsSync(file)).toBe(false);
});
