import { checkProject } from "../check-project";
import { INCLUDED_LIBRARIES, loadLibrary, parseLibrary } from "../libraries";

test("includes files without mistakes", () => {
	const files = INCLUDED_LIBRARIES.map(loadLibrary);
	for (const { guid, major } of files) {
		expect(guid).toMatch(/^\{[0-9A-F-]{36}\}$/);
		expect(major).toBeGreaterThan(0);
	}
	const { libraries } = checkProject({
		files: [],
		libraries: files.map(({ code }) => code),
		hasAllModules: true
	});
	expect(libraries).toEqual(files.map(() => []));
});

test("reads which library a file is for", () => {
	const code = ' attribute lib_guid="{A}"\r\nAttribute Lib_Version = "2.10"\r\n';
	expect(parseLibrary(code)).toEqual({ code, guid: "{A}", major: 2, minor: 10 });
	expect(parseLibrary("")).toEqual({ code: "", guid: undefined, major: 0, minor: 0 });
});
