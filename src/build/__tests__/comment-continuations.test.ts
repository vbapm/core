import { unwrapVbaCommentContinuations, wrapVbaComment } from "../comment-continuations";

const prefix = "'";
const maxLineLength = 1023;
const continuedBodyLength = maxLineLength - prefix.length - " _".length;
const finalBodyLength = maxLineLength - prefix.length;

const wrap = (comment: string) => wrapVbaComment(prefix, comment, "\n", "TestModule");

// Position-dependent text, so that lost, added or reordered characters are detected.
const createText = (length: number) =>
	Array.from({ length: Math.ceil(length / 6) }, (_, index) => String(index).padStart(6, "0"))
		.join("")
		.slice(0, length);

describe.each([2, 3, 25])("comment wrapped onto %i physical lines", lineCount => {
	const continuedLength = (lineCount - 1) * continuedBodyLength;

	test.each([
		["a short final line", createText(continuedLength + 10)],
		["a full final line", createText(continuedLength + finalBodyLength)],
		["a short final line ending in ` _`", `${createText(continuedLength + 10)} _`],
		["a full final line ending in ` _`", `${createText(continuedLength + finalBodyLength - 2)} _`]
	])("round-trips with %s", (_description, comment) => {
		const wrapped = wrap(comment);
		const lines = wrapped.split("\n");

		expect(lines).toHaveLength(lineCount);
		expect(lines.every(line => line.length <= maxLineLength)).toBe(true);

		const following = "\nPublic Value As Long\n";
		expect(unwrapVbaCommentContinuations(`${wrapped}${following}`)).toBe(
			`${prefix}${comment}${following}`
		);
	});
});

test("rejoins a line shortened to keep a surrogate pair whole", () => {
	const comment = `${"x".repeat(1019)}\u{1F600}${"y".repeat(50)}`;
	const wrapped = wrap(comment);

	expect(wrapped.split("\n").map(line => line.length)).toEqual([1022, 53]);
	expect(unwrapVbaCommentContinuations(wrapped)).toBe(`${prefix}${comment}`);
});

test("leaves a one-short line alone when the next line does not start with a surrogate pair", () => {
	const code = `${prefix}${"x".repeat(1019)} _\n${prefix}next comment\n`;

	expect(unwrapVbaCommentContinuations(code)).toBe(code);
});
