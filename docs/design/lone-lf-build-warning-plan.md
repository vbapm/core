# Warn on Lone LF in VBA Source During Build

## Goal

Warn when a VBA source component contains LF (`\n`) characters that are not
part of CRLF (`\r\n`) line endings. This catches files rewritten with LF-only
endings before VBAPM stages them for import. The warning must not modify the
file or stop the build.

## Implementation

1. Add a fast, linear scan of each component's decoded `code` during
   `loadFromProject`, after project and dependency components have been
   assembled. A `\n` is lone when the preceding character is not `\r`.
2. Emit one warning per affected component through the existing reporter.
   Include the source path, lone-LF count and a suggestion to save with CRLF.
   Add a dedicated message identifier in `src/messages.ts`.
3. Keep the check diagnostic-only: preserve the original source and continue
   through staging and import. Do not normalize line endings as part of this
   change.

Scanning decoded text makes the check independent of the source encoding and
avoids confusing bytes in UTF-16 or other supported encodings with line
endings. Its work is linear in source length and requires no extra file reads.

## Tests

Add focused coverage to `src/build/__tests__/load-from-project.test.ts`:

- CRLF-only and files without line endings do not warn.
- LF-only and mixed CRLF/LF files warn with the expected count and path.
- The warning does not reject loading or alter the component's source.
- If supported by the existing fixtures, verify the check works for a
  non-UTF-8 or UTF-16 source after decoding.

## Acceptance Criteria

- A build containing a lone LF reports a warning before the component is
  staged for import.
- CRLF input remains warning-free.
- The build continues and the source bytes are not rewritten by the check.
- The check covers project components and dependencies included in the build.
