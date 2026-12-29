# Plan: Unicode string literals and portable builds

Status: not started. To be implemented in its own branch.

## Goal

Source files are UTF-8 by default, so an editor or a coding agent can add any
Unicode character to them. Excel cannot: `Component.Import` reads files in the
local Windows codepage.

This plan covers two related changes:

1. When a string literal contains characters that the build encoding lacks, the build
   expresses them with `ChrW()`.
2. A new `[build].encoding` option chooses that encoding: the local codepage, or strict
   ASCII for a build whose code is the same on every computer.

For example, on a `windows-1252` computer:

```vb
' Source
text = "Hello 😊 How are you?"

' Imported into the workbook
text = "Hello " & ChrW(-10179) & ChrW(-8694) & " How are you?"
```

`vba extract` should restore the original literal, so that a build followed by an
extract leaves the source unchanged.

## Build encoding

```toml
[build]
encoding = "strict-ascii"
```

| Value | Imported code |
|---|---|
| `"local"` (default) | Uses the Windows codepage of the computer that runs the build. Only characters missing from it are converted. |
| `"strict-ascii"` | Contains only ASCII. Every other character is converted, including `é`. |

ASCII bytes mean the same in every Windows codepage, so a `strict-ascii` build imports
the same code in France and in Japan. In that mode, `"Café"` becomes
`"Caf" & ChrW(233)`. The code is harder to read in the VBA editor, which is why it is
not the default.

`ascii` and `us-ascii` stay accepted as aliases, as they are today for targets.

### Why `[build]` and not `target`

`target.encoding` already exists and accepts `ascii`, but it is in the wrong place:

- `target` describes the output type and the folder of its XML files. An `encoding` there
  looks like the encoding of those files.
- It cannot be set for a blank target. `vba build --target xlsm` creates one without an
  encoding, so packages cannot use it.
- `[source].encoding` and `[build].encoding` show the direction of the conversion.

Only the `[build]` section of the project being built counts. That of a dependency is
ignored.

`build-dir` could later move to the same section. That is not part of this plan.

### Other codepages

`[build].encoding` only accepts the two values above. Excel always imports in the local
codepage, so any other value is either the same as `"local"` or garbles the text.
`"utf-8"`, for example, is accepted for a target today and has that effect.

### Migration

`target.encoding` was released in 0.9.0, so it has to keep working for now:

- Accept it with a deprecation warning that shows the `[build]` equivalent.
- Fail if both are set and differ.
- Warn if it names a codepage other than the local one.

### Displaying the text

A portable build gives strings the same value everywhere, but `MsgBox` only shows
characters of the local codepage. An international project should use a function that
calls the Windows API `MessageBoxW`, such as `MsgBoxU`. Its arguments can be converted
literals like any other expression. Document this with the option. vbapm does not
replace `MsgBox` calls.

## What happens today

`stageBuildGraph` encodes each component for the target. A character that the
target encoding lacks is handled as follows:

| Where | Result |
|---|---|
| Comment on its own line (`' note 😊`) | HTML entity, decoded on extract |
| String literal | Build fails |
| Comment after code (`x = 1 ' 😊`), `Rem` comment | Build fails |
| Identifier (`Dim 数 As Long`) | Build fails |

The failure is safe, but the message gives a character offset in the whole file
instead of a file, line and solution.

## Build

### Where

In `stageBuildGraph`, before the text is encoded. The build encoding is known
there, and comments are already converted and wrapped there. Put the logic in a new
file, `src/build/string-literals.ts`.

### Finding the literals

Scan each logical line (physical lines joined by ` _`) into string literals,
comments and other code. The scanner has to handle:

- `""` as an escaped quote inside a literal
- `'` inside a literal, which does not start a comment
- `'` and `Rem` comments, which may contain quotes
- bracketed expressions such as `[A1 & "😊"]`, which Excel evaluates as text and
  whose contents are therefore not VBA literals

Only literals with at least one character missing from the build encoding are
rewritten. `é` stays as it is in a `windows-1252` build, but not in a `strict-ascii`
one. All other text stays identical.

### Replacement

- Write one `ChrW()` per UTF-16 code unit, so two for an emoji. Code units from
  `&H8000` are written as negative numbers (value − 65536).
- Join the parts with ` & `, and leave out empty strings: `"😊"` becomes
  `ChrW(-10179) & ChrW(-8694)`.
- Add parentheses when the literal is next to an arithmetic operator (`+`, `-`, `*`,
  `/`, `\`, `^`, `Mod`), since these bind tighter than `&`. They are not needed for
  assignments, arguments, comparisons or `&`.

### Where `ChrW()` is not allowed

VBA requires a constant or a plain literal in these places, so the replacement would
not compile:

- `Const` declarations and `#Const`
- default values of `Optional` parameters
- `Lib` and `Alias` in `Declare` statements
- `Attribute` lines and the designer section of `.frm` files, such as `Caption`

The build must fail there with a clear error. For a `Const`, suggest a function or a
variable that is assigned at run time. For a form's `Caption`, suggest setting it in
`UserForm_Initialize`.

These cases matter more with `strict-ascii`, where an accented `Const` is enough to stop
the build.

### Comments

Convert comments after code (`x = 1 ' é`) and `Rem` comments to HTML entities, like
comments on their own line. Without this, `strict-ascii` would reject most projects that
are not written in English. Extract has to decode them as well, and entities already
present in such comments have to be escaped so that they survive the round trip. The
scanner above finds these comments reliably, unlike the current regular expressions.

The added length counts towards the line limits below. A comment after code cannot be
split like one on its own line, so test how VBA continues it. If it cannot be continued,
the build fails with a clear error.

### Line length

VBA allows 1,023 characters per physical line and 24 line continuations per logical
line. One emoji adds more than 30 characters, so a line can easily become too long.

If a rewritten physical line exceeds 1,023 characters, split it with ` _`:

1. Prefer to break after a generated ` & `.
2. Otherwise, break after another `&` or a comma outside literals.
3. Otherwise, split the literal itself: `"abc" & _` then `"def"`. Never split between
   the two quotes of `""`.

The ` _` counts towards the 1,023 characters. A comment at the end of the statement
stays on the last physical line. Continuations already in the source count towards
the limit of 24. If the statement still does not fit, the build fails and suggests
splitting it into several statements.

The limits are already defined in `comment-continuations.ts`. Move them to a shared
place.

### Errors

Replace the current message with one that names the file, the line, the character and
the reason, and that lists all problems at once:

```
These characters do not exist in the build encoding "windows-1252":

  src/Greeting.bas:12  😊 (U+1F60A) in a Const, which cannot use ChrW()
  src/Greeting.bas:40  数 (U+6570) in an identifier
```

## Extract

The workbook contains the `ChrW()` form. Without a reverse step, each extract would
replace the readable literal in the source.

Turning every `ChrW()` back into a character is not an option, because it would also
rewrite calls that the developer wrote on purpose. Use the existing source file to
decide instead:

1. Compute a key for each logical line in both the source and the export. In the key,
   continuations are joined and each chain of literals and `ChrW(<number>)` calls is
   folded into a single literal. The key is only used for comparison, never written.
2. For each exported line that contains `ChrW`, find the source line with the same key.
   If the key occurs more than once, match them in order.
3. If there is a match, keep the source text, including its line breaks.
4. Otherwise, keep the exported text. The line is new or was edited in Excel, and its
   `ChrW()` code is correct as it is.

Handwritten `ChrW()` calls are preserved, since the source line that matches them
contains them too. The key does not depend on the build encoding, so a workbook built
with `strict-ascii` or on a Japanese computer can be extracted on a French one.

This has to run before the project and the export are compared, so that an unchanged
file is not reported as changed.

**Limitation:** if a line is edited in Excel, its literals stay in the `ChrW()` form in
the source.

## Checks

Unit tests:

- the example above, BMP characters, emoji with several code points, and characters
  that exist in the build encoding
- `strict-ascii`: the same project gives identical staged files whatever the local
  codepage is
- `[build].encoding`: default, aliases, unsupported values, blank targets, a dependency
  with its own `[build]` section, and `target.encoding` alone, equal and in conflict
- comments after code and `Rem` comments, including ones that contain quotes or entities
- `""`, apostrophes in literals, quotes in comments, and bracketed expressions
- literals next to arithmetic operators
- each place where `ChrW()` is not allowed
- lines of exactly 1,023 and 1,024 characters after replacement, a single literal that
  must be split, existing continuations, and more than 24 continuations
- extract: unchanged, edited, duplicated and wrapped lines, and handwritten `ChrW()`

End-to-end tests with Excel:

- build, then run a macro that returns the `AscW()` codes of a string, to prove the
  value at run time is right
- build a statement that needed wrapping, and check that it compiles
- build, then extract, and check that the source is byte-for-byte identical, with both
  `local` and `strict-ascii`
- in the multilingual CI jobs, build one `strict-ascii` project on each locale and check
  that the exported code is the same

## Order of work

1. `[build].encoding` and the migration of `target.encoding`
2. String literals and line wrapping, with the reverse step on extract
3. Comments after code and `Rem` comments
4. README: the option, its limits and the `MsgBox` note

`strict-ascii` is only practical after step 3, so document it in the README last.

## Open questions

- **`ChrW` or `VBA.ChrW$`?** `ChrW()` is easier to read. `VBA.ChrW$` returns a `String`
  instead of a `Variant` and still works if the project defines its own `ChrW`.
  Suggestion: use `ChrW`, and fail if the project defines a procedure with that name.
- **Is the 1,023 limit counted in characters or bytes?** This matters for codepages 932,
  936, 949 and 950. It has to be tested in Excel, and also applies to comments (see
  [comment-continuations.md](../design/comment-continuations.md)).
- **How long can a logical line be?** Check whether VBA has a limit below 25 full
  physical lines, or rejects very long chains of `&`.
- **Are `.frx` files portable?** They store control captions in a binary format that vbapm
  copies unchanged. If the text depends on the codepage, `strict-ascii` cannot guarantee
  portable forms.

## Out of scope

- Identifiers. Renaming them would change the code's public interface.
