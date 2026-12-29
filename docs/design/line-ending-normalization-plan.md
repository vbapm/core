# Normalize VBA Line Endings During Build

## Goal

Build VBA source correctly whether it is saved with CRLF (`\r\n`) or LF (`\n`)
line endings. VBAPM converts line endings to CRLF in the staged copy that is
imported, and never modifies the source files. Files with mixed line endings
also build, but emit a warning because they are rarely intentional.

The conversion is lossless: a VBA string literal cannot contain a line break,
so changing line endings cannot change the meaning of the code.

## Behavior

| Source file | Staged copy | Message |
| --- | --- | --- |
| All CRLF, or no line endings | Unchanged | None |
| All LF | Converted to CRLF | Debug log only |
| Mixed | Converted to CRLF | One warning per file |

LF-only files do not warn because LF can be a deliberate choice: export already
honors `end_of_line = lf` from `.editorconfig`.

A lone CR (`\r`) is also converted, matching how `BY_LINE` splits lines during
export.

## Implementation

### 1. Normalize while staging

In `stageBuildGraph`, normalize `component.code` before the comment
transformation and encoding:

```ts
const LONE_LINE_ENDING = /\r(?!\n)|(?<!\r)\n/g;

const source = component.code.replace(LONE_LINE_ENDING, "\r\n");
```

- Run it before comment wrapping, which reuses each line's existing ending for
  the continuation lines it inserts. A final comment without a line ending uses
  CRLF.
- Use the result for both the comment transformation and the text given to
  `createNamedHtmlEntityHandler`. Leave `component.code` unchanged.
- This covers project sources, development sources and dependencies.

### 2. Warn on mixed line endings

Each replacement adds exactly one character, so the count needs no second scan:

```ts
const converted = source.length - component.code.length;
const isMixed =
	converted > 0 && component.code.includes("\r") && component.code.includes("\n");
```

Emit one warning per mixed file through the existing reporter, with the source
path, the number of converted line endings and a suggestion to save the file
with consistent line endings. Add a dedicated identifier to `src/messages.ts`.
For other converted files, write a debug log only.

### 3. Fix the final newline added on export

`insertFinalNewline` in `src/build/transforms/editor-config.ts` always appends
`\n`, even when the rest of the file uses CRLF. When exported code has no final
newline and `insert_final_newline` is enabled, VBAPM therefore creates a mixed
file, which would trigger the new warning on the next build.

Pass the selected `newLine` to `insertFinalNewline` and append that instead.

### 4. Update the build documentation

`docs/design/build.md` says `transform-build-graph` converts line endings to
`\r\n`, but `toCompiled` does nothing and the build does not call it. Describe
the conversion as part of staging instead.

## Performance

When staging starts, `component.code` is a decoded JavaScript string. The ANSI
bytes exist only after `iconv.encode`, so a byte-based pass would have to run on
the encoded buffer. That would be safe for the supported ANSI code pages,
because `0x0A` and `0x0D` never occur inside a multibyte character.

Median time per file, in milliseconds, for synthetic VBA source encoded as
Windows-1252 (Node 26, Windows 11):

| Step | 200 KB CRLF | 200 KB LF | 2 MB CRLF | 2 MB LF |
| --- | --- | --- | --- | --- |
| `/\r\n\|\r\|\n/g` | 0.14 | 0.13 | 4.8 | 4.7 |
| **`LONE_LINE_ENDING` (chosen)** | **0.08** | **0.14** | **1.7** | **4.8** |
| Byte loop on the encoded buffer | 0.28 | 0.72 | 2.7 | 7.8 |
| Existing comment transformation | 0.35 | 0.34 | 4.6 | 3.8 |
| Existing `iconv.encode` | 0.71 | 0.71 | 12.3 | 12.1 |

The byte loop is slower in every case, and `iconv.encode` dominates either way.
The chosen expression matches only the line endings that need converting, so
CRLF files, the common case, have no replacements to make.

## Export Behavior

Export writes CRLF unless `.editorconfig` sets `end_of_line = lf` for the VBA
file extensions. An LF project without that setting builds correctly, but its
first export converts the files to CRLF and produces whole-file diffs. Document
`end_of_line = lf` as the way to keep VBA sources in LF.

## Out of Scope

- Preserving each file's existing line endings on export.
- A command to add VBAPM's configuration files to an existing repository.
- Power Query formulas, which are staged separately and which the add-in already
  normalizes.

## Tests

In `src/build/__tests__/stage-build-graph.test.ts`:

- CRLF, LF, lone-CR and mixed versions of the same source produce identical
  staged bytes, containing only CRLF line endings.
- The same holds for a comment long enough to be wrapped, for UTF-16 source and
  for a multibyte target code page such as Windows-932.
- A mixed file emits one warning with the expected path and count.
- CRLF-only files, LF-only files and files without line endings do not warn.
- Staging changes neither `component.code` nor the source file.

In a new `src/build/transforms/__tests__/editor-config.test.ts`:

- With `insert_final_newline`, a missing final newline is added as CRLF by
  default and as LF with `end_of_line = lf`.
- An existing final newline is not duplicated.

## Acceptance Criteria

- Projects with CRLF, LF or mixed VBA source build without manual conversion.
- Every staged VBA component contains only CRLF line endings.
- Only files with mixed line endings emit a warning, and it does not stop the
  build.
- The build never rewrites source files.
- Export does not introduce mixed line endings.
