# Plan: Unicode characters in string literals

Status: not started. To be implemented in its own branch.

## Goal

Source files are UTF-8 by default, so an editor or a coding agent can add any
Unicode character to them. Excel cannot: `Component.Import` reads files in the
target codepage (`target.encoding`, or the local Windows codepage).

When a string literal contains characters that the target codepage lacks, the
build should express them with `ChrW()`. For a `windows-1252` target:

```vb
' Source
text = "Hello 😊 How are you?"

' Imported into the workbook
text = "Hello " & ChrW(-10179) & ChrW(-8694) & " How are you?"
```

`vba extract` should restore the original literal, so that a build followed by an
extract leaves the source unchanged.

## What happens today

`stageBuildGraph` encodes each component for the target. A character that the
target codepage lacks is handled as follows:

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

In `stageBuildGraph`, before the text is encoded. The target codepage is known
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

Only literals with at least one character missing from the target codepage are
rewritten. `é` stays as it is in a `windows-1252` target. All other text stays
identical.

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
variable that is assigned at run time.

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
These characters do not exist in the target encoding "windows-1252":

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
contains them too. The key does not depend on the codepage, so a workbook built on a
Japanese machine can be extracted on a French one.

This has to run before the project and the export are compared, so that an unchanged
file is not reported as changed.

**Limitation:** if a line is edited in Excel, its literals stay in the `ChrW()` form in
the source.

## Checks

Unit tests:

- the example above, BMP characters, emoji with several code points, and characters
  that exist in the target codepage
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
- build, then extract, and check that the source is byte-for-byte identical

## Open questions

- **`ChrW` or `VBA.ChrW$`?** `ChrW()` is easier to read. `VBA.ChrW$` returns a `String`
  instead of a `Variant` and still works if the project defines its own `ChrW`.
  Suggestion: use `ChrW`, and fail if the project defines a procedure with that name.
- **Is the 1,023 limit counted in characters or bytes?** This matters for codepages 932,
  936, 949 and 950. It has to be tested in Excel, and also applies to comments (see
  [comment-continuations.md](../design/comment-continuations.md)).
- **How long can a logical line be?** Check whether VBA has a limit below 25 full
  physical lines, or rejects very long chains of `&`.

## Out of scope

- Comments after code and `Rem` comments. They could use HTML entities like other
  comments, but extract would have to decode them as well. Until then, they get the
  improved error.
- Identifiers. Renaming them would change the code's public interface.
