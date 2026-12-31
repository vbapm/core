import { checkSyntax } from "../syntax";

const procedure = (...lines: string[]) => ["Sub A()", ...lines, "End Sub"].join("\r\n");

test("finds nothing in valid code", () => {
	expect(checkSyntax("")).toEqual([]);
	expect(checkSyntax(procedure('MsgBox "é 😊" & _', "    ChrW$(&H3B1)"))).toEqual([]);
});

test("gives the position in UTF-16 units", () => {
	expect(checkSyntax(procedure('s = "é 😊" + : x = 1', "y = (1"))).toEqual([
		{ kind: "expected", message: "Expected an expression", line: 2, column: 14 },
		{ kind: "expected", message: "Expected `)`", line: 3, column: 7 }
	]);
});

test("checks code that is larger than the initial memory", () => {
	const code = procedure('Debug.Print "text"\r\n'.repeat(200_000) + "x =");
	expect(checkSyntax(code)).toMatchObject([{ line: 200_002 }]);
	expect(checkSyntax(procedure())).toEqual([]);
});
