# vbapm

A package manager and build tool for VBA. It lets you version-control your VBA source code and Excel XML structure as plain text files, then build them back into a working workbook or add-in.

Support for other MS Office file format is planed.

## Installation

### Option 1: Install as a global npm package

**Prerequisites:** [Node.js](https://nodejs.org/) v22 or higher.

```txt
npm install -g vbapm
```

### Option 2: Standalone installer

<details>
<summary>Installation instructions</summary>

**Windows**

In powershell, run the following:

```txt
iwr https://raw.githubusercontent.com/vbapm/installer/refs/heads/main/install.ps1 | iex
```

**Mac**

In terminal, run the following:

```txt
curl -fsSL https://raw.githubusercontent.com/vbapm/installer/refs/heads/main/install.sh | sh
```

For more recent versions of Office for Mac, you will need to trust access to the VBA project object model for vbapm to work correctly:

<details>
  <summary>Trust access to the VBA project object model</summary>
  <ol>
    <li>Open Excel</li>
    <li>Click "Excel" in the menu bar</li>
    <li>Select "Preferences" in the menu</li>
    <li>Click "Security" in the Preferences dialog</li>
    <li>Check "Trust access to the VBA project object model" in the Security dialog</li>
 </ol>
</details>



</details>

<hr>

If you run into any issues during installation, please see the [known issues](https://github.com/vbapm/installer#known-issues) for the installer or [create a new issue](https://github.com/vbapm/installer/issues/new) with details about what's happening.

:rocket: You're ready to go! Open a new command-line session (cmd / terminal) and try `vba --help`

> **macOS users:** You must enable "Trust access to the VBA project object model" in Excel → Preferences → Security for vbapm to work.

## Getting Started

### Initialize a project from an existing workbook

If you already have an `.xlsm` or `.xlam` file and want to start managing it with vbapm, use the `--from` flag:

```txt
vba new my-project --from "C:\path\to\existing.xlsm"
```

If you want to start in the current directory instead of creating a new one:

```txt
vba init
```

This creates a new directory `my-project/` containing:

```
my-project/
├── vbaproject.toml          # Project manifest (name, target type, sources)
├── src/                     # Extracted VBA source files
│   ├── Module1.bas          #   Standard modules → .bas
│   ├── Sheet1.cls           #   Document modules → .cls
│   ├── ThisWorkbook.cls     #   Workbook module → .cls
│   ├── MyClass.cls          #   Class modules → .cls
│   └── UserForm1.frm        #   UserForms → .frm
├── target/                  # Extracted Excel XML structure
│   ├── [Content_Types].xml
│   └── xl/
│       ├── workbook.xml
│       ├── worksheets/
│       ├── styles.xml
│       └── ...
├── build/                   # Built workbook (customizable via build-dir in vbaproject.toml)
│   └── my-project.xlsm
└── .git/, .gitignore, ...   # Git version control (by default)
```

vbapm automates two extraction steps:

1. **VBA source code** — The vbapm add-in runs a macro that extracts every `VBComponent` from the workbook as its native file type, along with a `project.json` listing non-built-in references.

2. **XML structure** — The workbook is unzipped and its internal XML (sheets, styles, ribbon, etc.) is extracted to `target/`.

> Use `vba init --from existing.xlsm` instead of `vba new` if you want to initialize in the *current* directory rather than creating a new one.

### The basic workflow

Once your project is initialized, the day-to-day loop is:

1. **Edit** your source files in `src/` and register new ones with [`vba add`](#add)
2. **Build** the workbook with [`vba build`](#build)
3. **Test** your macros in Excel, or use [`vba run`](#run) from the command line
4. **Extract** changes back to source with [`vba extract`](#extract), then `git diff` and commit

### Putting it together

```txt
# Start with a new project from an existing file
vba new expense-tracker --from C:\workbooks\budget-2025.xlsm
cd expense-tracker

# Make edits to src/ files, then rebuild
vba build --open

# After tweaking in Excel, capture the changes
vba extract

# Commit your work
git add . && git commit -m "Add expense tracker project"
```

### Programmatic Usage

You can also use `vbapm` as a library (e.g. from a VS Code extension):

```js
const { buildProject, loadProject, env } = require("vbapm");

// Override working directory
env.cwd = "/path/to/project";

const project = await loadProject();
await buildProject(project);
```

## Usage

### `new`

Create a new folder with a blank/generated vbapm project inside

Create a folder "project-name" with a blank xlsm project:

```txt
vba new project-name.xlsm
```

(equivalent to above)

```txt
vba new project-name --target xlsm
```

Create a folder "from-existing" with a project from an existing workbook:

```txt
vba new from-existing --from existing.xlsm
```

Create a blank package for sharing as a library between projects:

```txt
vba new json-converter --package
```

By default, `vba new` initializes a git repository and creates `.gitignore`, `.gitattributes` and `.editorconfig` template files. Use `--no-git` to skip git init and `--no-conf` to skip the template files:

```txt
vba new project-name.xlsm --no-git
vba new project-name.xlsm --no-conf
```

On Windows, use `--background` to create or import the workbook in a hidden Excel instance instead of the one you have open:

```txt
vba new project-name.xlsm --background
```

### `init`

Create a blank/generated vbapm project in the current folder

Create a blank xlsm project with the current folder's name:

```txt
vba init --target xlsm
```

Create a project from an existing workbook:

```txt
vba init --from existing.xlsm
```

Create a blank package:

```txt
vba init --package
```

By default, `vba init` initializes a git repository and creates `.gitignore`, `.gitattributes` and `.editorconfig` template files. Use `--no-git` to skip git init and `--no-conf` to skip the template files:

```txt
vba init --target xlsm --no-git
vba init --target xlsm --no-conf
```

On Windows, use `--background` to create or import the workbook in a hidden Excel instance instead of the one you have open:

```txt
vba init --from existing.xlsm --background
```

On macOS, `--background` has no effect: the running Excel application is always used.

### `add`

Create a new source file in `src/` and register it in `vbaproject.toml`.

Create a standard module:

```txt
vba add Module1
```

Create a class module:

```txt
vba add JsonParser --type class
```

Register an existing source file by path (no overwrite):

```txt
vba add .\src\Test.bas
```

Create and register a file in a nested path (missing folders are created):

```txt
vba add .\src\features\auth\LoginHelper.bas
```

Add a development-only source to `[dev-src]`:

```txt
vba add TestHelpers --dev
```

### `declare`

Describe the libraries in `[references]` for the checks of `vba build`, which can then find undeclared names (Windows only). It writes a file for each library and lists it in `[declarations]`. See [Library declarations](docs/guides/declarations.md).

```txt
vba declare
vba declare Scripting ADODB
```

### `build`

Build an Excel workbook from the project's source. The built file is written to the directory specified by `build-dir` in `vbaproject.toml` (defaults to `build/`). If a previously built file is found it is moved to a `.backup` directory under the build directory to protect against losing any previously saved work.

To output the built file in the project root instead, set `build-dir = "."` in `vbaproject.toml`.

Build a project:

```txt
vba build
```

Build and open a project for editing:

```txt
vba build --open
```

Build a package using a blank target:

```txt
vba build --target xlsm
```

Build a project, excluding any development src, dependencies, or references:

```txt
vba build --release
```

Check the VBA code without building the workbook or opening Excel:

```txt
vba build --check
```

It shows the same warnings as `vba build` for the code that VBA cannot compile. The command fails if it finds a problem or cannot check a file, so it can be used in CI. Combine it with `--target` or `--release` to check what these builds would use.

Update only the VBA source in an existing built target, without rebuilding the workbook:

```txt
vba build --vba-only
```

This is equivalent to `vba update` and requires the target to already exist in the build directory.

### `extract`

Once you've completed your edits and are ready to commit your changes, extract your project with `vba extract`.

Extract a project:

```txt
vba extract
```

Extract a previously-built package:

```txt
vba extract --target xlsm
```

Only extract the XML files (skip VBA source extraction):

```txt
vba extract --xml-only
```

Only extract the VBA source (skip XML extraction):

```txt
vba extract --vba-only
```

> **Note:** `vba export` is deprecated and will be removed in a future version. Use `vba extract` instead.

### `update`

`vba update` writes the current VBA source directly into an existing built target file (including one currently open in Excel), without going through a full build cycle.

Update VBA source in the built target:

```txt
vba update
```

Update VBA in a specific target type:

```txt
vba update --target xlsm
```

Update excluding dev-src, dev-dependencies, and dev-references:

```txt
vba update --release
```

Update and leave the target open in Excel after updating:

```txt
vba update --open
```

### `open`

`vba open` opens the current built target file in Excel. This is a convenience shortcut when you want to start editing a target you've already built.

Open the built target:

```txt
vba open
```

Open a specific target type:

```txt
vba open --target xlsm
```

Inspect all reachable Excel instances without opening the target:

```txt
vba open --check
```

Open or check a specific Excel file instead of the current project's built target. For `--check`, an absolute path checks that exact location; a filename or relative path searches open workbooks by filename only, reports `match = "filename_only"`, and omits `target.path`:

```txt
vba open --file "test_fake_addin.xlsm"
vba open --check --file "test_fake_addin.xlsm"
```

The command prints a TOML report. It lists exact-path matches and other open files with the same name, along with each instance's process ID when available, visibility, and workbook access. `access = "read_write"` indicates Excel has the file open for editing; `access = "unknown"` means Excel's access state could not be determined. An empty `[[instances]]` list means no matching files were found in inspected instances. If `uninspected_excel_process_ids` is present, those Excel processes could not be queried, so the absence is inconclusive.

```toml
[target]
path = "build/demo.xlsm"
name = "demo.xlsm"
open = true
same_name_elsewhere = true
match_count = 2

[[instances]]
file_path = "build/demo.xlsm"
match = "exact_path"
source = "workbook"
process_id = 1234
visible = true
access = "read_write"

[[instances]]
file_path = "C:/other/demo.xlsm"
match = "same_name_different_location"
source = "workbook"
process_id = 5678
visible = false
access = "read_only"
```

### `close`

`vba close` closes the built target file that is currently open in Excel. By default changes are **discarded** — pass `--save` to keep them.

Close the built target (discard unsaved changes):

```txt
vba close
```

Close and save changes:

```txt
vba close --save
```

Close a specific target type:

```txt
vba close --target xlsm
```

### `run`

`vba run` opens the built workbook in Excel, runs a public VBA function, captures its return value and prints it to stdout.

#### Syntax

```txt
vba run <Module.Function> [<arg1> <arg2> ...] [--file PATH] [--target TYPE]
```

#### VBA code conventions

The `vba run` command calls a **public function** (not a `Sub`). The function:
- Must be `Public`
- Must return a `String` (or a type that VBA can coerce to a string)
- Can accept up to 10 arguments (passed positionally from the CLI)
- Arguments arrive as `Variant` on the VBA side

```vb
' (Module: Messages.bas)
Public Function SayHi(Name As Variant) As String
  SayHi = "Howdy " & Name & "!"
End Function
```

```txt
vba run Messages.SayHi Tim
Howdy Tim!
```

#### Passing arguments

Arguments are passed positionally and arrive as `Variant` in VBA:

```txt
# Single argument
vba run ExcelManipulator.WriteCell "Sheet1,5,3,Hello World"

# Multiple arguments
vba run Math.Add 3 7

# Quoted strings with spaces
vba run Messages.SayHi "Tim Hall"
```

#### Return value

If the VBA function returns a string, it is printed to stdout. This is how you receive data back from Excel.

If the function returns a JSON string matching `{"success": true/false, "messages": [...], "errors": [...]}` it is parsed as a structured result.

#### Targeting options

Run against the built project (default — run from project directory):

```txt
vba run ExcelManipulator.AddSheet "MyNewSheet"
```

Run against a specific file:

```txt
vba run Messages.SayHi Tim --file "C:\path\to\workbook.xlsm"
```

Run against a specific target type (if project has multiple targets):

```txt
vba run MyModule.MyFunction arg1 --target xlsm
```

#### Practical workflow for Excel manipulation

```
vba add ExcelManipulator
# → edit src/ExcelManipulator.bas with your VBA functions
vba build
vba run ExcelManipulator.AddSheet "Report"
vba run ExcelManipulator.WriteCell "Report,1,1,Title"
vba run ExcelManipulator.GetCell "Report,1,1"
# → output: "Title"
```

Example VBA module for cell manipulation:

```vb
Public Function AddSheet(SheetName As Variant) As String
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Sheets.Add
    ws.Name = CStr(SheetName)
    AddSheet = "Created sheet: " & SheetName
End Function

Public Function WriteCell(Args As Variant) As String
    Dim parts() As String
    parts = Split(CStr(Args), ",")
    ThisWorkbook.Sheets(parts(0)).Cells(CLng(parts(1)), CLng(parts(2))).Value = parts(3)
    WriteCell = "Wrote '" & parts(3) & "' to " & parts(0) & "!" & parts(1) & "," & parts(2)
End Function

Public Function GetCell(Args As Variant) As String
    Dim parts() As String
    parts = Split(CStr(Args), ",")
    GetCell = CStr(ThisWorkbook.Sheets(parts(0)).Cells(CLng(parts(1)), CLng(parts(2))).Value)
End Function
```

> For complex operations, consider encoding data as JSON strings in arguments and parsing with a VBA JSON library.

## Tips

- **Build before running** — `vba run` targets the built workbook in `build/`, not the source files.
- **Extract after manipulation** — Changes made by macros (new sheets, cell values) live in the built workbook. Run `vba extract` to persist them back to source.
- **Close before rebuilding** — If a workbook is open in Excel, close it with `vba close --save` before running `vba build` again.
- **Run from the project root** — Commands expect `vbaproject.toml` in the current directory, unless you use `--file` to target a specific workbook.
- **Quote arguments with spaces** — Shell escaping is handled by vbapm, but wrap arguments containing spaces in quotes.
- **Use consistent line endings** — `vba build` accepts VBA source files with CRLF or LF line endings and warns about files that mix them. `vba extract` writes CRLF by default. To keep your VBA sources in LF, set `end_of_line = lf` for `*.{bas,cls,frm}` in `.editorconfig`.

## Manifest (vbaproject.toml)

The vbapm manifest (vbaproject.toml) serves as the foundation for your project and provides information on your package, source, dependencies, references, and targets, as detailed below.

### [project] or [package]

The `[package]` / `[project]` section includes general information about your package. You should choose `[package]` if your project is only intended to be used as a utility inside another project and `[project]` if your project is a standalone tool.

Here are the main properties:
- `name` (_required_): The name of the project/package
- `version` (_required_ for `[package]`): version number following [semver](https://semver.org/).
- `authors` (_required_ for `[package]`): name(s) of the author(s)
- `target` (_required_ for `[project]`): define what application/extension to use when building your project.
- `codename` custom VBA project name shown in the VBE (defaults to `"VBAProject"`)

**Example 1**
```toml
[project]
name = "awesome-excel-project"
target = "xlsm"
codename = "AwesomeProject"
```

**Example 2**
```toml
[package]
name = "awesome-vba-package"
authors = ["Me <me@email.com>"]
version = "0.1.0"
```

#### version
vbapm follows [Semantic Versioning](https://semver.org/). Make sure you adopt a compatible versioning approach if you intend to publish to the repository.

#### target
`target` is used to define what application/extension to use when building your project. It can be a string for the extension, in which case `target/` includes the source files for creating the target. Otherwise, `type` and `path` can be used to define a custom target path.

Example 1:
```toml
target = "xlsm"
# equivalent to target = { type = "xlsm", path = "target" }
```

Example 2:
```toml
target = { type = "xlam", path = "targets/xlam" }
```

#### codename

`codename` sets the VBA project name displayed in the Visual Basic Editor (VBE). When omitted, the default `"VBAProject"` is used. Only valid for `[project]` — ignored for `[package]`.

```toml
codename = "MyCustomProject"
```

`vba extract` updates `codename` to the VBA project name of the workbook. If the workbook has the default name, an existing `codename` is kept.


#### [build-dir]
`build-dir` specifies where the built `.xlsm` / `.xlam` file is written. Defaults to `"build"` when omitted. Set to `"."` to output in the project root.

```toml
build-dir = "."    # output to project root instead of build/
```

### [source.files]

Will contain the list of source code files to be included in the VBA-Enabled Document at build time.

Two listing modes are supported:

**Individual entries** — each file is listed explicitly by name (`name = "path"` or `{ path }`):

```toml
[source.files]
A = "src/A.bas"
B = "src/B.cls"
C = { path = "src/C.bas" }
```

Use this mode with `vba init --list-all` or `vba init --from <workbook>` for full control over which files are tracked.

**Wildcard entries** — groups of files are discovered by glob pattern (the default for `vba init`):

```toml
[source.files]
Objects = "src/Excel Objects/**/*.cls"
Forms = "src/Forms/**/*.frm"
Modules = "src/Modules/**/*.bas"
Classes = "src/Class Modules/**/*.cls"
```

Wildcards are expanded at build time — any file on disk matching the glob is picked up automatically, so you don't need to run `vba add` after creating a new module. When you delete a module in the VBE and run `vba extract`, the corresponding file on disk is removed automatically.

> **Note:** Wildcard and individual entries can coexist. Components already covered
> by an existing wildcard pattern do not get duplicate individual entries added which means the wildcard handles discovery on the next build or extract.
>
> **Legacy `[src]`:** Older manifests use a top-level `[src]` section. It is still
> accepted for backwards compatibility, but is deprecated — entries are treated
> as `[source.files]` and a warning is shown until the manifest is updated.

### [source]

Optional settings that control how source files are organised and written to disk.

```toml
[source]
# folder = "src"            # Implicit overridable default. 
subfolders = { Modules = "Modules", Forms = "Forms", Classes = "Classes" }
```

| Key | Default | Description |
|---|---|---|
| `folder` | `"src"` | Base directory for all source files (relative to project root). New components extracted from a workbook are placed under this directory. |
| `subfolders` | — | Organises source files into type-based subdirectories: `.bas` → `Modules/`, `.frm` → `Forms/`, `.cls` → `Classes/`. `Objects` maps document modules (`ThisWorkbook`, sheets) to a subfolder. |
| `encoding` | set by `vba init` or `vba extract` | Default encoding for source files (e.g. `"cp1252"`, `"utf-8"`, `"utf-8-bom"`). Can be overridden per-source in `[source.files]`. `vba init` uses `"utf-8"`, unless the folder already contains source files in another encoding. If it is missing, `vba extract` sets it to the encoding most of the existing non-ASCII source files use, or to `"utf-8"` if there are none, and adds an `encoding` to the entries of the files that differ. |
| `sort` | — | Enforce ordering in the `[source.files]` section. Options: `by-types` (group by component type), `alphabetical` (sort by name). |
| `include-empty-objects` | `true` | When `false`, blank document objects (ThisWorkbook, sheet modules) are skipped during export. |

**Encoding check:** `vba build` stops if a source file is not saved in its declared encoding, which can happen when an editor or a coding agent converts it. The error lists the files and suggests how to fix them. UTF-16 files must start with a byte order mark (BOM). See [Encoding check](docs/guides/encoding-check.md) to find out how to check and fix a file, or how to accept a correct file with `verify-encoding = false`.

**Importing and exporting by hand:** `vba build` and `vba extract` convert between the source encoding and the one Excel uses, so no extra steps are needed. **File > Import File** and **File > Export File** in the VBA editor don't: they always use the local Windows codepage. If you use them on UTF-8 source files, characters such as `é` will be garbled.

If you need to use them regularly, set `encoding` to your local codepage (for example, `"windows-1252"` for Western European languages) and convert any non-ASCII source files to it. Make sure your editor opens and saves the files in that encoding too.

### [dependencies]

The dependencies section lists the packages that your project depends on. Each dependency can be specified in one of three ways:

`name = "version"` or

- `version`
- `path`
- `git` (and `branch`, `tag` or `rev`, and `directory`). `commit` is another name for `rev`

```toml
[dependencies]
a = "1" # Equivalent to ^1
b = "=2.0.0" # Precisely 2.0.0
c = { version = "3" }

d = { path = "./packages/d" }

e = { git = "https://github.com/owner/e" } # Default branch
f = { git = "https://github.com/owner/f", branch = "dev" }
g = { git = "https://github.com/owner/g", tag = "v1.0.0" }
h = { git = "https://github.com/owner/h", rev = "abc1234" }

i = { git = "https://github.com/owner/packages", tag = "v1.0.0", directory = "i" } # In a folder
```

**Packages from GitHub:** `git` downloads a package from a public GitHub repository, which needs a `vbaproject.toml` at its root or in `directory`. The name of the dependency must be the name in this file. The commit is written in `vbaproject.lock`, so the next builds use the same code even if the branch or the tag moves. To update to the newest commit, delete `vbaproject.lock` and build again. Private repositories, other servers and packages that have `path` dependencies are not supported.

### [references]

- `version` (`"MAJOR.MINOR"`)
- `guid` (`"{...}"`)

```toml
[references]
Scripting = { version = "1.0", guid = "{...}" }
```

### [declarations]

The files that describe other libraries for the checks of `vba build`, by library name. They are never added to the built file. See [Library declarations](docs/guides/declarations.md).

```toml
[declarations]
Scripting = "declarations/Scripting.d.vba"
```

### [dev-src,dependencies,references]

`[dev-src]`, `[dev-dependencies]`, and `[dev-references]` are included during development and are excluded when building with the `--release` flag (i.e. `vba build --release`)

## Development

### Prerequisites

1. `git clone` this repo
2. Install [Node.js](https://nodejs.org/) v22 or later
   - Note: For CLI builds, Node v23+ only supports Windows x64 (win-x64). 32-bit Windows (win-x86) is no longer available upstream.
3. Install node-gyp dependencies for [Mac](https://github.com/nodejs/node-gyp#on-macos) or [Windows](https://github.com/nodejs/node-gyp#on-windows)

### Build

1. Run `pnpm install`
2. Run `pnpm run format`
3. Run `pnpm run build:cli`
   <br>It will build the CLI/library in `lib`, plus ensured vendor node runtime is available.
4. Run `pnpm run build:addins`
   <br>It will build the Excel addin that performs workbook/VBA operations from inside Office.

### Test

1. Run `pnpm test`
   <br>It will run unit tests
2. Run `pnpm run test:e2e`
   <br>It will run the end-to-end CLI scenarios in excel.e2e.ts, covering workflows like build, extract, new, and version against fixtures.
   <br>To keep temporary e2e work folders for manual inspection, set `KEEP_E2E_TMP=1` before running (PowerShell: `$env:KEEP_E2E_TMP=1; pnpm run test:e2e`, cmd: `set KEEP_E2E_TMP=1 && pnpm run test:e2e`).
   <br>To echo each e2e command output even on successful runs, use `--verbose` (PowerShell: `pnpm run test:e2e:background -- --verbose`) or set `E2E_VERBOSE=1` (PowerShell: `$env:E2E_VERBOSE=1; pnpm run test:e2e:background`).

### Install local version

To install the local version you can use the `devinstall.ps1` script available in the installer submodule.

```powershell
# Update submodule
git submodule update --init --recursive installer

# Run devinstall
.\installer\devinstall.ps1
```

### Release

1. Run `pnpm version`
2. Run `pnpm run release`

## Acknowledgments

This project is a fork of the original [vba-blocks](https://github.com/vba-blocks/vba-blocks) project by [Tim Hall](https://github.com/timhall).
