# Plan: library declarations in `.d.vba` files

Status: done, except for what depends on the targets of other applications.

## Goal

The compile checks in `parser/vba-check` need to know what Excel, VBA and the other referenced
libraries contain. This is now in 6 text files such as `data/excel.txt`, in a format of our own that is
compiled into the checker.

Replace them with **declaration files** that look like VBA, as the `.d.ts` files of TypeScript look like
TypeScript:

- anyone who knows VBA can read, write and review them
- a package or a project can add the ones of other libraries through its manifest
- vbapm loads the ones that a project needs, from its target and its references

## Summary

| Question | Suggestion |
|---|---|
| Can the files use the VBA syntax? | Yes, with 3 additions: `Class`, `Module` and `Alias`. Most other details already have an attribute in VBA |
| How many files? | One per library: `Excel.d.vba`, `Scripting.d.vba` |
| How does a project get them? | vbapm includes the default ones of Excel and `MSForms`. Others, such as `Scripting`, come from a package or from the project itself |
| What is new in the manifest? | A `[declarations]` section, which lists the files that a package or a project provides |
| How are they chosen? | By the GUID of each reference and by the application of the target |
| What if there is none? | The library is unknown, so names that are not declared are not reported, as today |

## The file format

```vb
Attribute VB_Name = "Scripting"
Attribute Lib_Guid = "{420B2830-E718-11CF-893D-00A0C9054228}"
Attribute Lib_Version = "1.0"

Enum IOMode
    ForReading = 1
    ForWriting = 2
    ForAppending = 8
End Enum

Class Folders
    Attribute Lib_Closed = True
    Function Add(ByVal Name As String) As Folder
    Property Get Item(ByVal Key As Variant) As Folder
    Attribute Item.VB_UserMemId = 0
    Property Get Count() As Long
End Class

Class FileSystemObject
    Attribute VB_Creatable = True
    Attribute Lib_Closed = True
    Function FileExists(ByVal FileSpec As String) As Boolean
    Sub DeleteFile(ByVal FileSpec As String, Optional ByVal Force As Boolean)
End Class
```

Procedures have no body and no `End Sub`, like `Declare` and `Event` in VBA.

| Information | Now | In `.d.vba` |
|---|---|---|
| Library | `library Scripting {...} 1.0` | `VB_Name`, `Lib_Guid` and `Lib_Version` attributes |
| Enum | `enum`, names only | `Enum`, with the values |
| Functions used without an object | `module` | `Module ... End Module` |
| Object | `class`, and `interface` with the members | `Class ... End Class` with the members |
| Event | another `interface` | `Event` in the class |
| Method | `call` | `Sub` or `Function` |
| Property | `get`, `let`, `set` | `Property Get`, `Let`, `Set` |
| Member that is a variable | `var`, `read` | `Public Name As String`, `Public ReadOnly ...` |
| Default member | `*` | `Attribute Item.VB_UserMemId = 0` |
| Member that code should not use | `!Name` | `Attribute Name.VB_MemberFlags = "1"` |
| Hidden member | Not there | `Attribute Name.VB_MemberFlags = "40"` |
| Can be used with `New` | `new` | `Attribute VB_Creatable = True` |
| Members usable without the object, such as `Range` | `global` | `Attribute VB_GlobalNameSpace = True` |
| Has no other members than the listed ones | `closed` | `Attribute Lib_Closed = True` |
| Other name of a type | `alias OLE_COLOR` | `Alias OLE_COLOR As Long` |
| Type that VBA cannot express | `?` | `As Any` |

The `VB_` attributes are the ones that VBA writes in exported classes. The `Lib_` ones are ours, for what
VBA has no attribute for.

### Differences from VBA

- **Keywords can be names.** Excel has methods such as `Select` and parameters such as `To`.
- **Names that VBA does not accept are in brackets,** as in the Object Browser: `[_NewEnum]`.
- **Missing information is never a mistake in the code of the user.** Without `ByRef` or `ByVal`, the
  check of `ByRef` types is skipped. Without `Lib_Closed`, an unknown member is not reported. A file
  written by hand can be incomplete without causing false errors.
- **A class has the members that code can use,** as in the Object Browser. The generator merges the
  interfaces of COM: `Worksheet`, `_Worksheet` and `DocEvents` become a single class. Names such as
  `_Worksheet` remain valid as another name for it.
- **Comments are allowed** and can document a member later, for example in an editor.
- **`#If` is allowed,** for what differs in 32 bits or on a Mac.

The files are in UTF-8. They are never imported in Excel, so they don't need CRLF line endings. Our
`.gitattributes` turns the conversion off for `*.vba`, so it needs a rule for `*.d.vba`.

### What was tried

A script converted the 6 files to this format, without the values of the constants:

| | Now | `.d.vba` |
|---|---|---|
| Size of the 6 files | 732 kB | 1,298 kB |
| Compressed | 117 kB | 137 kB |

The current parser reads all of them in 24 ms with one thread, although it reports what is not VBA. The
checker can therefore use it instead of a separate reader, and still only load the libraries of the
project.

## Using them in a project

The section of the manifest is named `[declarations]` and not `[types]`, since the files also have functions
and constants, and `Type` has another meaning in VBA.

### Libraries of the target

Each application adds references by itself. They are not in the manifest, so the target gives them:

| Target | Application | Libraries, in order |
|---|---|---|
| `xlsx`, `xlsm`, `xlam` | Excel | `VBA`, `Excel`, `stdole`, `Office` |
| `docm`, `dotm` | Word | `VBA`, `Word`, `stdole`, `Office` |
| `pptm`, `ppam` | PowerPoint | `VBA`, `PowerPoint`, `stdole`, `Office` |
| `accdb` | Access | `VBA`, `Access`, `stdole`, `DAO` |

- **The ones of Excel are confirmed** by the References window of a new workbook, where `stdole` is called
  "OLE Automation". It is also the only application that vbapm supports today.
- **The ones of the other applications must be checked** in a new file of each, when vbapm supports their
  targets. The order matters when two libraries have the same name.
- **vbapm includes the files of the 4 libraries of Excel,** the one of `MSForms`, see below, and the ones of
  the other applications.
- This table is the only place that depends on the application. It can also say which class each document
  module has, such as `Workbook` for `ThisWorkbook` in Excel and `Document` for `ThisDocument` in Word.

#### Why `MSForms` is included

`MSForms` ("Microsoft Forms 2.0 Object Library") has the controls of forms, such as `TextBox` and `ComboBox`.
It is not a reference of a new workbook, but the VBA editor adds it by itself with the first form. For a
project with a form, it is therefore as much a default library as the 4 others. Without its file, all these
projects would lose the check of undeclared names, and their users never chose the reference.

Including the file in vbapm does not mean that it is always used. There are two options:

| Option | Advantage | Disadvantage |
|---|---|---|
| Use it in all Excel projects | Simpler | Accepts `Dim x As MSForms.TextBox` in a project without the reference, which Excel refuses |
| Use it only if the project has a form or the reference | The same as in Excel | Has to look for a form |

The second one was chosen. The form can be listed in `[source.files]`, found with a wildcard or come from a
dependency, so look at the files that the build loaded and not only at the manifest.

### Libraries of the references

Each entry of `[references]` already has a GUID. vbapm looks for a declaration file with the same GUID. The
references of dependencies count too, since the build adds them to the workbook.

Only the libraries that Office adds by itself to the projects of its applications are included in vbapm.
The user chose the other ones, such as
`Scripting`, and can add their declarations if needed. `Scripting` is common, so it is a good candidate for
the first package.

### Adding other libraries

A new `[declarations]` section lists the files that a manifest provides, by library name:

```toml
[references]
Scripting = { version = "1.0", guid = "{420B2830-E718-11CF-893D-00A0C9054228}" }

[declarations]
Scripting = "declarations/Scripting.d.vba"
```

`[references]` adds the library to the workbook, and `[declarations]` tells the checks what it contains.
They are separate because a package can describe a library without adding it: the build adds the references
of dependencies to the workbook.

The section works in two places:

- **In the project itself,** for a library that only this project uses.
- **In a package,** which other projects add as a normal dependency:

```toml
# vbaproject.toml of the package
[package]
name = "scripting-declarations"
version = "1.0.0"
authors = ["..."]

[declarations]
Scripting = "Scripting.d.vba"
```

```toml
# vbaproject.toml of the project
[dev-dependencies]
scripting-declarations = { path = "../scripting-declarations" }
```

This reuses what exists for dependencies. Only `path` can be used for now: `git` dependencies are not
implemented, and vbapm has no registry of its own yet. The [plan](PLAN-shared-declarations.md) to share
the files of common libraries adds dependencies from GitHub.

A package can also provide the declarations of a library that its own code references, so its users have
nothing to add.

**Declarations never end up in the workbook.** They only inform the checks, so the built file is the same
with or without them.

### Which file is used

1. Start with the libraries of the target and of all the references.
2. For each one, take the first file with the same GUID from the project, then its dependencies, then
   vbapm.
3. Load only these. A file that matches no reference is ignored, so a package can provide many.

| Case | Result |
|---|---|
| No file | The library is unknown. Names that are not declared are not reported in the whole project, since they could come from it. The build says so once and how to add the file |
| Two dependencies have the same library | The highest version of the library, or the first dependency if it is the same |
| The reference has a newer minor version than the file, or another major version | The library is unknown |
| The file has a mistake | A warning with the line, since the checks never stop a build. The library is unknown |
| Reference to another VBA project (`peer = true`), which has no GUID | The file is found by name |

### Packages for several applications

A package has no target of its own in most cases. Its code is checked with the target of the project that
uses it: a package that uses `Range` as in Excel would be reported in a Word project, which is the right
answer.

## Changes in the code

| Part | Change |
|---|---|
| `parser/vba-syntax` | Read declaration files. Normal code must not accept the additions |
| `parser/vba-check` | Get the libraries as text from the caller instead of 6 fixed ones |
| `run-scripts/declare.ps1` | Write the new format, with the values of the constants. `parser/read-libraries.ps1` runs it for the files of vbapm |
| WebAssembly module | Get the declaration files as input. They stay out of the module |
| `lib/` | Include the files of vbapm, copied by rolldown |
| `src/manifest` | Read, check and write `[declarations]`. If it is not written back, a command such as `vba add` could remove it |
| `src/build` | Find the files for the project. Its modules, its dependencies and its references are already loaded there |
| `[source.files]` | A wildcard such as `src/**/*` must skip `.d.vba` files, as it does for `.pq` files |

## Steps

All the steps are in the pull request of the syntax warnings,
[#192](https://github.com/vbapm/core/pull/192).

1. **Format.** Describe it in `docs/design`, and read it with the parser. Done, see
   [library-declarations.md](../design/library-declarations.md).
2. **Conversion.** Generate the 6 files again and remove the `.txt` ones. The results of all the tests of
   `vba-check`, which come from Excel, must stay the same. The file of `Scripting` is only kept for these
   tests. Done: the 6 files take 1,242 kB, or 157 kB compressed, with the values of the constants.
3. **Loading.** Give the libraries to the checker as text, and add the checks to the WebAssembly module.
   Done: the files of vbapm are in `src/vba/libraries`, and the one of `Scripting` is with the tests.
4. **Use in `vba build`.** Choose the libraries from the target and the references, and show the compile
   errors as warnings. Done, with these limits:
   - Undeclared names are only reported if all the modules of the workbook are known. The names of the
     sheets come from the files of the target, and a new workbook (`--target` without a target in the
     manifest) has none.
   - On a Mac, the files of Excel for Windows are used too, with the functions that only exist on a Mac.
     What is missing in Excel for Mac is not reported. Separate files for Mac can be added later.
5. **Manifest.** Add `[declarations]`, in projects and packages. Done, see the
   [guide](../guides/declarations.md).
6. **Generator.** A command such as `vba declare ADODB` writes the file of a referenced library that is
   installed on the computer. The file can then be committed for the CI or for a Mac. Done: it reads the
   registered library in Windows PowerShell, without Excel. All the 400 libraries that could be read on a
   computer gave files without mistakes.
7. **Other applications.** Generate `Word`, `PowerPoint`, `Access` and `DAO`. This only needs the
   applications, so it can be done before vbapm supports their targets. Done: they are used when a project
   references one of them. The 4 files take 1,616 kB, or 188 kB compressed.

Steps 1 to 4 are useful without the manifest, and 5 without the generator.

## Tests

- Each row of the format table, and each addition refused in normal code
- Converted files give the same results as the current ones
- A file with missing information gives no false error
- Libraries of each target
- `MSForms` with a form in the manifest, in a wildcard and in a dependency, with only the reference and
  without both
- `Scripting` with and without its declarations, and the message of the build without them
- Same GUID in the project, a dependency and vbapm, and two dependencies with different versions
- Older and newer versions than the reference, a file with a mistake and a library without a file
- The built workbook is the same with and without `[declarations]`
- `vba add` and `vba extract` keep the section

## Risks

- **Versions of Office.** The files come from one version of Excel. A newer one can have more members, so
  they must be generated again from time to time. Members of a class with `Lib_Closed` are the ones that
  could be reported by mistake.
- **Quality of other packages.** A wrong file gives wrong warnings. The message should say which file the
  information comes from.
- **Size.** Four more applications add to the download of vbapm. If it gets too large, only Excel is
  included and the others become packages.

## Open questions

1. Should a package be able to say which applications it supports? `vba add` or the build could then refuse
   it with a clear message.
2. Should a VBA package generate a declaration file of its own public code, for projects that reference
   its add-in with `peer = true`?
