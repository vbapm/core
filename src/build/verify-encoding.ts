import * as iconv from "iconv-lite";
import {
	checkUtf8,
	Codepage,
	codepageToLabel,
	labelToCodepage,
	sniffEncoding
} from "./encoding-sniffer";
import { detectEncoding, inferEncodings, TRUSTED_CONFIDENCE } from "./infer-source-encodings";

export interface EncodingProblem {
	/** Whether the build should stop, or only show a warning. */
	severity: "error" | "warning";
	/**
	 * - `mismatch`: the file is in another encoding.
	 * - `missing-bom`: the file is in UTF-16, but does not start with a BOM.
	 * - `mixed`: some lines are in UTF-8 and others are not.
	 * - `lost`: characters were replaced by U+FFFD before the file was saved.
	 */
	reason: "mismatch" | "missing-bom" | "mixed" | "lost";
	/** Encoding that the file is in, if it could be determined. */
	actual?: { label: string; certain: boolean };
	/** First line that shows the problem, from 1. */
	line?: number;
	/** Characters of the file that the declared encoding does not have. */
	unsupported: string[];
	/**
	 * Whether the content is also valid in the declared encoding, so that it may be right.
	 * `verify-encoding = false` hides these problems. The others would lose characters.
	 */
	isGuess: boolean;
}

const DOUBLE_BYTE_CODEPAGES = new Set([
	Codepage.Windows932,
	Codepage.Windows936,
	Codepage.Windows949,
	Codepage.Windows950
]);
const REPLACEMENT_CHARACTER = Buffer.from("\uFFFD");
const NON_ASCII = /[^\0-\x7F]/;
/** iconv-lite decodes the unassigned bytes of some codepages to C1 control characters. */
const INVALID_OR_UNASSIGNED = /[\u0080-\u009F\uFFFD]/;

/**
 * Check that the content of a source file matches its declared encoding.
 *
 * @param data - Content of the file.
 * @param declaredLabel - Declared encoding. Unsupported labels are ignored, since
 *   they are reported separately.
 * @param localLabel - Local codepage, assumed when nothing else identifies the content.
 * @returns The most important problem, or `undefined` if there is none.
 */
export function verifyEncoding(
	data: Buffer,
	declaredLabel: string,
	localLabel: string
): EncodingProblem | undefined {
	const declared = labelToCodepage(declaredLabel);
	if (declared === Codepage.Unknown || data.length === 0) return;

	const isUtf16 = declared === Codepage.UTF16LE || declared === Codepage.UTF16BE;
	const { encoding, hasBom } = sniffEncoding(data);
	if (hasBom && encoding !== "utf8") {
		const actual = encoding === "utf16le" ? Codepage.UTF16LE : Codepage.UTF16BE;
		return actual === declared ? undefined : mismatch(codepageToLabel(actual));
	}

	// UTF-16 requires a BOM, even if it is declared
	const utf16 = detectUtf16(data, isUtf16);
	if (utf16) return { ...mismatch(codepageToLabel(utf16)), reason: "missing-bom" };

	const isAscii = data.every(byte => byte < 0x80);
	if (isAscii && !isUtf16) return;

	const lines = splitLines(data);
	const utf8Label = hasBom ? "utf-8-bom" : "utf-8";

	if (declared === Codepage.UTF8) {
		if (encoding === "utf8") {
			if (!data.includes(REPLACEMENT_CHARACTER)) return;
			return lost("warning", lines, true);
		}

		const line = findLine(lines, bytes => checkUtf8(bytes) === "invalid");
		const actual = guessCodepage(data, localLabel);
		const codepage = labelToCodepage(actual?.label ?? localLabel);
		if (hasPlausibleUtf8Line(lines, codepage)) return mixed(line, false);
		return mismatch(actual, line);
	}

	if (declared === Codepage.Ascii || isUtf16) {
		const line = isUtf16 ? undefined : findLine(lines, bytes => bytes.some(byte => byte > 0x7f));
		if (isAscii || encoding === "utf8") {
			return mismatch(utf8Label, line, isUtf16 ? [] : findUnsupported(data, declared));
		}
		const actual = guessCodepage(data, localLabel);
		return mismatch(actual, line);
	}

	// Only Windows codepages from here
	const isGuess = !hasBom && isValidInCodepage(data, declared, localLabel);
	if (data.includes(REPLACEMENT_CHARACTER)) return lost("error", lines, isGuess);

	if (encoding === "utf8") {
		const isPlausible = !isGuess || isPlausibleUtf8(data, declared);
		return {
			severity: isPlausible ? "error" : "warning",
			reason: "mismatch",
			actual: { label: utf8Label, certain: isPlausible },
			line: findLine(lines, bytes => checkUtf8(bytes) === "multi-byte"),
			unsupported: isPlausible ? findUnsupported(data, declared) : [],
			isGuess
		};
	}
	if (hasPlausibleUtf8Line(lines, declared)) {
		return mixed(
			findLine(lines, bytes => isPlausibleUtf8Line(bytes, declared)),
			isGuess
		);
	}

	return verifyCodepageBytes(data, lines, declared, isGuess);
}

/** Look for bytes that the codepage does not assign, and for signs of another codepage. */
function verifyCodepageBytes(
	data: Buffer,
	lines: Buffer[],
	declared: Codepage,
	isGuess: boolean
): EncodingProblem | undefined {
	const label = codepageToLabel(declared);
	const detection = detectEncoding(data);
	const guess = detection.kind === "codepage" ? detection.guess : undefined;
	const other =
		guess && guess.confidence >= TRUSTED_CONFIDENCE && guess.label !== label
			? { label: guess.label, certain: false }
			: undefined;

	const line = findLine(lines, bytes => INVALID_OR_UNASSIGNED.test(iconv.decode(bytes, label)));
	if (line === undefined && !other) return;
	return {
		severity: isGuess ? "warning" : "error",
		reason: "mismatch",
		actual: other,
		line,
		unsupported: [],
		isGuess
	};
}

/**
 * Whether a file can be decoded without losing anything. Unassigned bytes reach Excel
 * unchanged if it reads files in the same codepage. That is how a workbook from another
 * region is extracted and built on this machine.
 */
function isValidInCodepage(data: Buffer, codepage: Codepage, localLabel: string): boolean {
	const label = codepageToLabel(codepage);
	const text = iconv.decode(data, label);
	return label === localLabel ? !text.includes("\uFFFD") : !INVALID_OR_UNASSIGNED.test(text);
}

function mismatch(
	actual: string | EncodingProblem["actual"],
	line?: number,
	unsupported: string[] = []
): EncodingProblem {
	if (typeof actual === "string") actual = { label: actual, certain: true };
	return { severity: "error", reason: "mismatch", actual, line, unsupported, isGuess: false };
}

function mixed(line: number | undefined, isGuess: boolean): EncodingProblem {
	return { severity: "error", reason: "mixed", line, unsupported: [], isGuess };
}

function lost(
	severity: EncodingProblem["severity"],
	lines: Buffer[],
	isGuess: boolean
): EncodingProblem {
	const line = findLine(lines, bytes => bytes.includes(REPLACEMENT_CHARACTER));
	return { severity, reason: "lost", line, unsupported: [], isGuess };
}

/** Same rules as for source files without a declared encoding on extract. */
function guessCodepage(data: Buffer, localLabel: string): EncodingProblem["actual"] {
	const inferred = inferEncodings(new Map([["", data]]), [], {
		label: localLabel,
		code: new Set()
	});
	if (inferred.undetermined.size > 0) return;
	return { label: inferred.exceptions.get("") ?? inferred.default, certain: false };
}

/**
 * Recognize UTF-16 without a BOM. The ASCII characters of VBA source contain a zero byte
 * in UTF-16, and other encodings have none. Unless UTF-16 is declared, expect more than a
 * few of them, since they could be stray bytes.
 */
function detectUtf16(
	data: Buffer,
	isDeclared: boolean
): Codepage.UTF16LE | Codepage.UTF16BE | undefined {
	let even = 0;
	let odd = 0;
	for (let i = 0; i < data.length; i++) {
		if (data[i] !== 0) continue;
		if (i % 2 === 0) even++;
		else odd++;
	}
	if (even + odd === 0 || (!isDeclared && even + odd < data.length / 10)) return;
	return odd >= even ? Codepage.UTF16LE : Codepage.UTF16BE;
}

function hasPlausibleUtf8Line(lines: Buffer[], codepage: Codepage): boolean {
	return lines.some(line => isPlausibleUtf8Line(line, codepage));
}

function isPlausibleUtf8Line(line: Buffer, codepage: Codepage): boolean {
	return checkUtf8(line) === "multi-byte" && isPlausibleUtf8(line, codepage);
}

/**
 * Text in a Windows codepage can be valid UTF-8 by accident. For example, "É" and a
 * non-breaking space in windows-1252, "แบบ" in windows-874 and "模" in windows-936 are.
 * Such text is short and decodes to unlikely characters ("ɠ", "Ẻ" and "ģ"), so expect
 * something that a tool would really have saved.
 */
function isPlausibleUtf8(data: Buffer, codepage: Codepage): boolean {
	const text = data.toString("utf8");
	const isDoubleByte = DOUBLE_BYTE_CODEPAGES.has(codepage);
	const label = codepageToLabel(codepage);

	const isPlausible = (character: string) => {
		const codePoint = character.codePointAt(0)!;
		if (codePoint >= 0x10000) return true;
		// Two bytes in UTF-8, like a single character in these codepages
		if (isDoubleByte && codePoint < 0x800) return false;
		const isPunctuationOrSymbol = codePoint >= 0x2000 && codePoint <= 0x27bf;
		return isPunctuationOrSymbol || canEncode(character, label);
	};
	if (nonAsciiCharacters(text).some(isPlausible)) return true;

	return !isDoubleByte && /[^\0-\x7F]{2}/u.test(text);
}

function findUnsupported(data: Buffer, codepage: Codepage): string[] {
	const label = codepageToLabel(codepage);
	return nonAsciiCharacters(data.toString("utf8").replace(/^\uFEFF/, "")).filter(
		character => !canEncode(character, label)
	);
}

function nonAsciiCharacters(text: string): string[] {
	return [...new Set(text)].filter(character => NON_ASCII.test(character));
}

function canEncode(character: string, label: string): boolean {
	return iconv.decode(Buffer.from(iconv.encode(character, label)), label) === character;
}

function splitLines(data: Buffer): Buffer[] {
	const lines: Buffer[] = [];
	let start = 0;
	for (let end = data.indexOf(0x0a); end !== -1; end = data.indexOf(0x0a, start)) {
		lines.push(data.subarray(start, end));
		start = end + 1;
	}
	lines.push(data.subarray(start));
	return lines;
}

function findLine(lines: Buffer[], predicate: (line: Buffer) => boolean): number | undefined {
	const index = lines.findIndex(predicate);
	return index === -1 ? undefined : index + 1;
}
