# Plan: verify the declared source encoding

Status: implemented in `src/build/verify-encoding.ts` and
`src/build/report-encoding-problems.ts`.

## Goal

An `encoding` in `vbaproject.toml` is a promise about the bytes of the source files.
Editors and coding agents can break it without noticing. For example, a project
declares `windows-1252`, and an agent adds an emoji and saves the file as UTF-8.

The build should detect this and explain the cause, instead of importing garbled
text or failing later with an unrelated message.

The declaration and the file can stop matching in three ways:

- **A file is edited** by a tool that saves it in another encoding, as above.
- **A file is added** in another encoding. It may be copied into a folder covered by a
  wildcard, exported by hand from the VBA editor, or registered with `vba add`.
- **The declaration is changed** without converting the files.

`vba init` and `vba extract` already detect the encoding of existing files when they
declare one, but nothing checks the files after that.

## What happened before

The build checks that the declared *label* is supported (`validateDeclaredEncodings`).
It does not check the *content*: `validateEncoding` skips every file with a declared
encoding, and iconv-lite decodes invalid bytes without an error.

Results for a `windows-1252` target:

| Declared | Actual content | Result |
|---|---|---|
| `windows-1252` | `"é😊"` saved as UTF-8 | Builds, with `"Ã©ðŸ˜Š"` in the workbook |
| `utf-8` | `é` in a comment, saved as cp1252 | Builds, with `&#xfffd;` in the comment |
| `utf-8` or `ascii` | `é` in a literal, saved as cp1252 | Fails, but blames the character `�` |

The first two cases are the most harmful, because the build succeeds. If the module is
then changed in Excel, the next extract writes the damaged text to the source file. In the
second case, the original characters cannot be recovered from it.

## Checks

Run these on the raw bytes of each file with a declared encoding. A file with only
ASCII bytes passes immediately, unless UTF-16 is declared.

| # | Declared | Condition | Result |
|---|---|---|---|
| 1 | Any | The BOM belongs to another encoding | Error |
| 2 | UTF-16 | No BOM | Error |
| 3 | `ascii` | A byte from `0x80` | Error |
| 4 | UTF-8 | Invalid UTF-8 | Error |
| 5 | Windows codepage | A byte that the codepage does not assign | Error, or warning for the local codepage |
| 6 | Windows codepage | The whole file is valid UTF-8 with multi-byte characters | Error if plausible, otherwise warning |
| 7 | UTF-8 or Windows codepage | Some lines are plausible UTF-8, others are not valid UTF-8 | Error, "mixed encodings" |
| 8 | Any | Contains `EF BF BD`, the UTF-8 form of `�` | See below |

Notes:

- **Check 1:** `utf-8` accepts files with or without a BOM, and so does `utf-8-bom`.
- **Check 2:** UTF-16 is ambiguous without a BOM, so it is required, and `vba extract` always
  writes it. UTF-16 without a BOM is also an error if another encoding is declared. It is
  recognized by its zero bytes.
- **Check 5:** encoding the text again and comparing the bytes is not enough. iconv-lite
  decodes the unassigned byte `0x81` in `windows-1252` to U+0081 and encodes it back to
  the same byte. Look for U+0080–U+009F and U+FFFD, as `canDecode` does in
  `infer-source-encodings.ts`. If the declared codepage is the local one, such bytes
  reach Excel unchanged, so the build still works. This can happen when a workbook from
  another region is extracted on this machine, and is only a warning.
- **Check 7:** this happens when a tool appends UTF-8 text to a file without converting
  the rest.
- **Check 8:** a tool read the file in the wrong encoding and saved it, so the original
  characters are lost. Changing the declaration does not help, and the message should
  say to restore the file from version control. This takes priority over 6 and 7. It is
  an error for a Windows codepage. For UTF-8, it is a warning, since `�` can be there on
  purpose.

### False positives

Text in a Windows codepage can be valid UTF-8 by accident, even in single-byte codepages:

| Codepage | Text | Read as UTF-8 |
|---|---|---|
| 1252 | `É` and a non-breaking space, as in `VALIDÉ : oui` | `ɠ` |
| 874 | `แบบ` | `Ẻ` |
| 932 | `ﾃｱ` | `ñ` |
| 936 | `模`, `位`, `小` | `ģ`, `λ`, `С` |
| 949 | `표` | `ǥ` |

Double-byte codepages are the most exposed. Taken alone, 1,920 of the 21,791 double-byte
characters in codepage 936 are also valid UTF-8, as are 1,027 of 17,048 in 949 and 837 of
13,503 in 950.

Being valid UTF-8 is therefore not enough for an error. The text must also be plausible,
with at least one of these:

- a character outside the Basic Multilingual Plane, such as an emoji
- punctuation or a symbol from U+2000 to U+27BF
- a character that the declared codepage has too, such as `é` for `windows-1252`
- for single-byte codepages, two non-ASCII characters in a row

For double-byte codepages, only characters of three or four bytes in UTF-8 count.

If the whole file is valid but not plausible UTF-8, check 6 shows a warning. Check 7 ignores
such lines.

A few very short texts are still rejected by mistake, such as `MANHÃ…` in `windows-1252` or
`С…` in `windows-1251`, if a line has no other non-ASCII text. Saving and
declaring the file as UTF-8 solves this, as does the override below.

### Override

`verify-encoding = false` on the entry of a file accepts its content, for a correct file that
looks like another encoding:

```toml
[source.files]
RepairText = { path = "src/RepairText.bas", encoding = "windows-1252", verify-encoding = false }
```

- It only hides guesses, where the content is also valid in the declared encoding. Content
  that would lose characters is still rejected.
- It can be set on an individual entry or a wildcard, with the same precedence as `encoding`.
  Under `[source]`, it is rejected, since it would be easy to turn off the check for good.
- Warnings about uncertain cases mention it. Errors that it could hide only link to
  [encoding-check.md](../guides/encoding-check.md), which explains how to check the file first.
  Otherwise, a tool that has just broken a file could make the build pass without repairing it.
  Other errors and the files of dependencies show neither, since it would not help.

`sniffEncoding` does not make this distinction when `vba extract` infers an undeclared
encoding, so a file whose only non-ASCII text is `位` is declared as UTF-8.

### What cannot be detected

A file in one single-byte codepage that is declared as another, such as cp1250 text
declared as `windows-1252`, usually contains only valid bytes. jschardet scores are too
low for VBA source to prove such a mistake (see
[source-target-encoding.md](../design/source-target-encoding.md)). The build only shows a
warning when a score reaches `TRUSTED_CONFIDENCE` for another codepage.

## Error message

Report all files at once, with the first line that shows the problem. Suggest a fix
that works for the content:

- If all characters exist in the declared encoding, offer both solutions: save the file
  in that encoding, or change the declaration.
- If some do not, name them and only suggest changing the declaration.
- If UTF-8 is declared but the file is not valid UTF-8, use `detectEncoding` to suggest
  the encoding, with the same thresholds as `vba extract`. If the result is not reliable,
  say so and do not suggest one.

```
The content of these source files does not match their declared encoding:

  src/Greeting.bas:12
    Declared as "windows-1252" in [source], but saved as UTF-8.
    It contains characters that do not exist in "windows-1252": 😊 (U+1F60A)

    To keep this file in UTF-8, declare it in vbaproject.toml:

      [source.files]
      Greeting = { path = "src/Greeting.bas", encoding = "utf-8" }

An editor or a coding agent may have saved the file in another encoding.
```

If the file is covered by a wildcard, the suggested entry is an addition, since an
individual entry takes precedence over the wildcard.

A character that is valid in the source encoding but missing from the *target* codepage
is a different problem, covered by
[PLAN-unicode-string-literals.md](PLAN-unicode-string-literals.md).

## Implementation

- Add `src/build/verify-source-encoding.ts` with a function that takes the bytes and the
  declared label, and returns the problem found, if any. It should not read files or
  throw, so that it is easy to test.
- Call it where the raw bytes are available, in `Component.load`, and collect the
  problems in `loadFromProject` for both `[source.files]` and `[dev-src]`.
- Report the problems before the components are sorted. Sorting reads
  `Attribute VB_Name`, which cannot be found in a file that was decoded as UTF-16 by
  mistake, so the user would see "No attribute VB_Name found" instead.
- Extend `checkUtf8` in `encoding-sniffer.ts` to return the position of the first
  invalid byte, for the line number.
- Use the same function in `vba add` (see below).
- Add an `ErrorCode` for the mismatch and a `Message` for the warnings.

**`vba add`:** when it registers an existing file, it does not look at the content. A
`windows-1252` file added to a UTF-8 project gets an entry without an `encoding`, so it is
read as UTF-8. Verify the file at that point. If it does not match the encoding that would
apply, write the detected `encoding` in its entry, or fail without changing the manifest if
it cannot be determined. The build check remains necessary for files that a wildcard picks
up.

**Dependencies:** check them too, but only show a warning that names the package. The
user cannot fix its files, and the build works today.

**Extract:** no check is needed. It replaces changed files with the workbook's content in
the declared encoding, which also repairs a file saved in the wrong one.

## Tests

- each row of the checks table, and each row of the "today" table as a regression test
- ASCII files under every supported encoding
- all multilingual fixtures with their correct encoding, which must pass without a
  warning
- short Chinese, Korean and Japanese comments, for false positives
- several invalid files in one build, individual entries, wildcards, `[dev-src]` and
  dependencies
- `vba add` with an existing file that matches, one that differs, and one whose encoding
  cannot be determined
- the suggested manifest entry, applied to the project, makes the build pass
