# Changelog

All notable changes to this project will be documented in this file.

The format is based on [Keep a Changelog](https://keepachangelog.com/en/1.0.0/),
and this project adheres to [Semantic Versioning](https://semver.org/spec/v2.0.0.html).

## [Unreleased]

### Added
- `vba build` now shows a warning with the file, line and column of the code that VBA cannot compile, such as syntax errors, undeclared names and wrong arguments. It does not stop the build. ([#192])
- `vba build --check` runs these checks without building the workbook or opening Excel. It fails if it finds a problem, so it can be used in CI. ([#198])
- A `[declarations]` section in `vbaproject.toml` lists files that describe other libraries, such as `Scripting`, for these checks. `vba declare` writes these files from the libraries installed on Windows. ([#192])
- Dependencies from public GitHub repositories, such as `dictionary = { git = "https://github.com/owner/dictionary", tag = "v1.0.0" }`. `branch` or `rev` (or `commit`) can be used instead of `tag`, and `directory` selects a package in a folder of the repository. The commit is kept in `vbaproject.lock`. ([#197])

### Fixed
- A package that cannot be found or downloaded now shows the reason instead of "Unable to resolve dependency graph". ([#197])
- `vba build` now builds a workbook module with a custom code name (e.g. `MyProjectWB`) into the workbook's document module instead of a class module, so that its event handlers run. ([#169](https://github.com/vbapm/core/issues/169))
- `vba extract` and `vba init --from` now record the VBA project name of the workbook as `codename` in `vbaproject.toml`, so the next `vba build` no longer resets it to `VBAProject`. ([#170](https://github.com/vbapm/core/issues/170))

## [0.12.0] - 2026-12-30

### Breaking changes
- The `vbapm` package is now ESM-only. CommonJS consumers must replace `require("vbapm")` with an ESM `import`.

### Added
- `vba open --file=PATH` to open an Excel file outside the current project's built targets or check open workbooks by filename when given a non-absolute path.
- `vba open --check` to report same-name files across Excel instances as TOML, including access state and instance details ([#171](https://github.com/vbapm/core/pull/171)).
- `vba e` as a short alias for `vba extract`.
- `vba extract --keep-open` to leave the target workbook open after extraction.
- `vba extract` preserve stable Excel differential-format indexes during extraction and remap worksheet and table references. Use `--skip-dxf-index-normalization` to disable this normalization.
- `vba extract` exports Power Query definitions as `.pq` files and registers their source mappings in `vbaproject.toml`.
- `vba build` imports Power Query formulas from `.pq` source files, creating queries that are missing from the workbook and updating existing queries. `vba add <name>.pq` creates and registers a new Power Query source file.
- `vba build` now accepts VBA source files with LF line endings, converting them to CRLF for the import without modifying the source files. Files with mixed line endings emit a warning.

### Changed
- `vba build` now stops when the content of a source file does not match its declared encoding, and suggests how to fix it. Uncertain cases and files of dependencies only show a warning. Set `verify-encoding = false` on the entry of a file that is correct but looks like another encoding. UTF-16 source files must have a BOM. ([#189])
- `vba add` now declares the encoding of an existing file individually if it differs from the one declared for the project. ([#189])
- `vba init` and `vba new` now set `[source].encoding` to `"utf-8"`. If the folder already contains source files in another encoding, `vba init` declares that encoding instead. ([#178])
- `vba extract` now sets `[source].encoding` when it is missing, based on the existing source files or to `"utf-8"` if they contain only ASCII, and declares the files that differ individually. It stops without changing any source file if an encoding cannot be determined. ([#178])

### Fixed
- `vba extract` no longer adds a lone LF as the final newline of files with CRLF line endings.
- `vba new` now honors `--background` and the `background` setting, and `vba test` now honors `--background`, which was ignored in favor of the setting.
- `vba extract` now writes source files in their declared encoding instead of always using UTF-8. ([#178], [#168](https://github.com/vbapm/core/issues/168))
- `vba init` now honors `--background` and the `background` setting, using a hidden Excel instance instead of the one the user has open. ([#167](https://github.com/vbapm/core/issues/167))
- `vba build` now fails with a clear error when a declared source or target encoding is not supported, instead of silently guessing the source encoding. ([#179])
- `vba build` now prefers BOM-detected UTF-8/UTF-16 and valid multibyte UTF-8 over statistical codepage guesses when suggesting source encodings, preventing incorrect Windows-codepage suggestions. ([#179])
- `vba init --from` now sets `build-dir = "."` when the workbook at the project root is given as a relative path, and no longer fails by copying that workbook onto itself.
- `vba init` now rejects positional arguments, which were silently ignored, and suggests the matching option (e.g. `--from "Book.xlsx"`).
- `vba build` and `vba extract` now preserve non-ASCII comment characters and literal HTML entities across round-trips. ([#176])
- `vba extract` no longer leaves stray ` _` continuation markers in long comments that `vba build` wrapped onto three or more lines.
- `vba extract` now rejoins long comments that `vba build` wrapped just before an emoji or another character outside the Basic Multilingual Plane.
- `vba build` now wraps comments after replacing characters missing from the target codepage with HTML entities, so the replacements no longer push lines past VBA's 1,023-character limit or prevent `vba extract` from rejoining them.
- `vba config --global <key> <value>` now saves the requested setting instead of consuming the key as an option value. ([#166](https://github.com/vbapm/core/issues/166))
- `vba extract` now handles a missing target directory by treating the previous worksheet-selection baseline as empty. ([#165](https://github.com/vbapm/core/issues/165))
- `vba build` and `vba update` now pass Power Query formulas to Excel through staged UTF-8 files, avoiding command-line length failures with large query sets.
- `vba extract` retries component exports that omit `Attribute VB_Name` and reports the component path if the retry also fails.
- `vba build` now rejects targets with missing or invalid worksheet relationships or worksheet parts before Excel encounters a cryptic save error.
- Updated Renovate dependencies, including TypeScript 7, while preserving Jest and Rollup compatibility.
- Fix error caused by missing script when using `--background` option by @oleandor. ([#164])

## [0.11.0] - 2026-10-15

### Deprecated
- `vba export` command is deprecated in favor of `vba extract`. It still functions but prints a deprecation warning and will be removed in a future version.
- The top-level `[src]` section in `vbaproject.toml` is deprecated in favor of `[source.files]`. Legacy manifests remain valid: `[src]` entries are treated as `[source.files]`, but a deprecation warning is printed until the manifest is updated.

### Added
- `vba host --close-addin` to close and unload the active Excel session's `vbapm.xlam` add-in without closing other workbooks.
- Windows-only `vba host` command to inspect running Excel instances and close all, visible, or invisible instances. Closing visible instances requires `--force` when unsaved or uninspectable workbooks are detected.
- `--vba-only` option for `vba build`, equivalent to `vba update`, to update VBA in an existing built target without rebuilding the workbook.
- `vba extract` command as the new canonical name for extracting source from a built target (replaces `vba export`).
- `include-empty-objects` option under `[source]` (default: `true`). When `false`, blank document objects (`ThisWorkbook`, sheet modules) are skipped during export, matching the pre-0.10 behavior. When `true`, all document objects are exported regardless of content.
- `[source]` table in `vbaproject.toml` for optional enforcement of source file ordering. Keys: `sort.by-types`, `sort.alphabetical`, `subfolders`. When absent, the tool detects and respects the existing convention without enforcement via `detectSrcStructure()`.
  - `folder` key (default: `"src"`). Controls the base directory for all source files. Set to a relative path like `"src/WorkbookName"` to nest sources under a subfolder. When absent, `"src"` is used implicitly — the key only needs to be written when overriding the default.
  - The `subfolders` key controls where new source files are placed (supports `Modules`, `Forms`, `Classes`, and `Objects` for document-type components like `ThisWorkbook` and `Sheet` modules). Example: `subfolders = { Modules = "Modules", Forms = "Forms", Classes = "Class Modules", Objects = "Excel Objects" }`.
  - The `sort.by-types` option will ensure that all Modules, Classes, Forms and Objects are kept together in `[src]`.
- Wildcard support in `[src]` entries (e.g. `Modules = "src/**/*.bas"`). Wildcards follow `minimatch` syntax and are applied to any key. This is the default for new projects. Use `--list-all` to opt into individual listing instead.
- `build-dir` field in `vbaproject.toml` to specify where the built `.xlsm`/`.xlam` is written. Defaults to `"build"` when omitted. Set to `"."` to output in the project root.
- `vba init --from workbook.xlsm` automatically sets `build-dir = "."` when the workbook is at the project root.
- `vbaproject.toml` now validates section keys and suggests corrections for snake_case misspellings (e.g. `build_dir` → `build-dir`, `src_encoding` → `src-encoding`).
- Peer references in `[references]` for referencing another VBA project (addin or workbook). A peer reference has no GUID or version and is declared as `AddinToolbox = { peer = true, path = "..." }`. `vba extract` detects peer references (empty GUID) and stores them with a path — relative when the peer lives inside the project folder or a sibling folder, absolute otherwise. `vba build` resolves the path and adds the reference via `References.AddFromFile`. Peer paths are written with forward slashes even on Windows (e.g. `path = "C:/Users/me/Toolbox/Toolbox.xlam"`).
- Global and project-local `vbapm.toml` settings for background Excel execution, with explicit CLI flags taking precedence over local and global configuration. Background mode is propagated explicitly through build, update, extract/export, and macro execution instead of relying on `VBA_BACKGROUND_BUILD`.
- `--background` flag on `vba build`, `vba update`, `vba extract`/`vba export`, and `vba run` to use a hidden Excel instance for that single invocation, overriding the configured default.
- `vba config` command to get and set configuration values (`vbapm config background true`, `--global`/`--local`, `--list`, `--unset`). Settings live in a `vbapm.toml` file, either project-local or global (next to the executable).

### Changed
- New projects (`vba init`, `vba new`) now default to wildcard entries (e.g. `Modules = "src/**/*.bas"`) instead of listing every source file individually.
- Source files are now written under `[source.files]` in `vbaproject.toml` instead of the top-level `[src]`. New manifests use `[source.files]`, and the deprecated `[src]` section is migrated to `[source.files]` on write.
- Wildcard entries in `[src]` now suppress duplicate individual entries on extract. When a component's path is already covered by an existing wildcard pattern, no redundant individual `[src]` listing is added, keeping `vbaproject.toml` clean.
- `src-encoding` has moved from `[project]`/`[package]` to `[source]` as `encoding`. Existing `vbaproject.toml` files with `src-encoding` under `[project]` or `[package]` will now receive a clear error message suggesting the migration. Per-source `encoding` on `[src]` entries is unchanged.

### Fixed
- Worksheet XML export now preserves the previous `activeCell` and `sqref` values when they are the only changes in a worksheet.
- Missing target files now report whether the target directory is missing and suggest `target.name` when matching workbook files are found.
- Name conflict resolution on extract: when a `[src]` entry (e.g. `Module1`) points to a different component name (`Validation.bas`) but the workbook also contains a real `Module1`, both entries are preserved with a warning about the rename.
- VBA addin errors now surface to the CLI via structured JSON output instead of being silently swallowed by `Err.Raise`.
- Windows path separators are normalized when comparing wildcard-covered paths during extract.
- Document objects (`ThisWorkbook`, sheet modules) are now placed in the correct subfolder (e.g. `src/Excel Objects/`) instead of being misclassified as class modules.
- `Workbooks.Open` in the VBA addin no longer triggers VBA events, preventing external addins from interrupting CLI operations.
- Referencing another VBA addin no longer produces a broken `version = "0.0", guid = ""` entry on extract. VBA project references are now preserved as peer references.


## [0.9.0-pre] - 2026-07-06

### Added
- Multilingual encoding support for VBA source files across Windows ANSI codepages (CP874, CP932, CP936, CP949, CP950, CP1250–CP1258). ([#103])
  - Source files can declare their encoding via `src-encoding` in `[project]`/`[package]` or per-source `encoding`.
  - Target encoding can be declared via `encoding` on `[project] target`.
  - Build-time validation fails with a `jschardet` suggestion when non-ASCII characters are detected without a declared encoding.
  - Transcoding during build (source → target encoding) and extract (system codepage → source encoding).
  - Extract warns when transcoding to a non-UTF encoding could lose characters.
  - When extracting from an existing workbook with `vba init --from`, encoding is auto-detected and written to `vbaproject.toml`.
- `vba init` and `vba new` now create starter `.gitignore`, `.gitattributes`, and `.editorconfig` files unless `--no-conf` flag is used. ([#64] and [#98]).
- New `open` command to open the current built target file in Excel ([#63]).
- New `close` command to close the current built target file in Excel, with optional `--save` flag ([#63]).
- Excel XML export: renames worksheet XML files to stable, identity-based names (`sht{codeName}.xml`) so that reordering sheets produces clean diffs with only ordering metadata changed ([#57]).

### Fixed
- XML formatting now uses CRLF line endings to match the OOXML standard ([#62]).
- Opening workbooks now matches by full path to avoid picking up same-named files from different directories.
- Minor XML export bug related to empty `dc:creator` element.

### Changed
- Switched package manager from npm to pnpm v11.

### Security
- Replaced shell-based `exec()` with `execFile()` (macOS) and `spawn()` (Windows) in bridge script runner to prevent shell injection from user-controlled arguments. ([#75])

## [0.8.0] - 2026-04-05

### Added
- XML formatting transformation that pretty-prints `.xml` and `.rels` files on export ([#47])
- Add `--xml-only` and `--vba-only` options when exporting ([#54])
- New `update` command that allows updating VBA source code directly into an existing built target file ([#56]).

### Fixed
- Extracting now preserves extra metadata fields from `[project]` and `[package]` sections instead of silently discarding them ([#47]).

## [0.7.0] - 2026-03-31

### Added
- New `add` command support to create and register source files ([#46]).
- Better error message when the file extension is included in the VBA Component name ([#39]).
- Add support for .xlam and .xlsx files ([#40]).

### Fixed
- Improved duplicate source detection across `src` and `dev-src`([#46]).
- Added VBA component name validation ([#46]).

## [0.6.15] - 2026-02-25

### Added
- Added installer submodule and integrated local installer workflow.

### Changed
- Updated Rollup build setup, including ESM rollup config usage.

### Fixed
- Fixed nested module resolution for vendored `archiver`.

## [0.6.14] - 2026-02-25

### Fixed
- Included `archiver` as a vendored dependency in release builds.

## [0.6.12] - 2026-02-23

First release of vbapm after forking vba-blocks v0.5.3.
Note: The online registry remains the vba-blocks.com registry.

### Changed
- Name was changed from "vba-blocks" to "vbapm"
- Project is now dual: CLI-tool and NPM package. NPM Package should be the preferred installation method.
- Update Node to v22
- Update dependencies (all moderate to critical vulnerabilities were resolved)
- VBScript replaced with PowerShell

[Unreleased]: https://github.com/DecimalTurn/vba-blocks/compare/v0.7.0...HEAD
[0.7.0]: https://github.com/DecimalTurn/vba-blocks/compare/v0.6.15...v0.7.0
[0.6.15]: https://github.com/DecimalTurn/vba-blocks/compare/v0.6.14...v0.6.15
[0.6.14]: https://github.com/DecimalTurn/vba-blocks/compare/v0.6.12...v0.6.14
[0.6.12]: https://github.com/DecimalTurn/vba-blocks/releases/tag/v0.6.12
[#40]: https://github.com/vbapm/core/pull/40
[#46]: https://github.com/vbapm/core/pull/46
[#39]: https://github.com/vbapm/core/pull/39
[#47]: https://github.com/vbapm/core/pull/47
[#54]: https://github.com/vbapm/core/pull/54
[#56]: https://github.com/vbapm/core/pull/56
[#63]: https://github.com/vbapm/core/pull/63
[#62]: https://github.com/vbapm/core/pull/62
[#64]: https://github.com/vbapm/core/pull/64
[#98]: https://github.com/vbapm/core/pull/98
[#164]: https://github.com/vbapm/core/pull/164
[#178]: https://github.com/vbapm/core/pull/178
[#179]: https://github.com/vbapm/core/pull/179
[#189]: https://github.com/vbapm/core/pull/189
[#176]: https://github.com/vbapm/core/pull/176
[#192]: https://github.com/vbapm/core/pull/192
[#197]: https://github.com/vbapm/core/pull/197
[#198]: https://github.com/vbapm/core/pull/198
