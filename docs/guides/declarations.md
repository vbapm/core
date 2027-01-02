# Library declarations

`vba build` shows a warning for the code that VBA cannot compile:

```txt
WARN: VBA cannot compile the code of these source files:

  src/Report.bas:12:5: `Totl` is not declared
```

To only run these checks, without building the workbook, use `vba build --check`. It fails if it finds a
problem.

To find a name that does not exist, it must know all the names that do. vbapm knows the libraries that
Excel adds to each project: `VBA`, `Excel`, `stdole` and `Office`, and `MSForms` when the project has a
form or its reference. It also knows `Word`, `PowerPoint`, `Access` and `DAO`. For any other library in
`[references]`, the build shows this message:

```txt
Undeclared names are not checked, because vbapm does not know what these libraries contain: Scripting.
Run "vbapm declare" to describe them, or see ...
```

The other checks, such as the syntax and the arguments of your own procedures, still work. To check
everything, add a declaration file for each library in the message.

## Add a declaration file

On Windows, this command writes the files of all these libraries and lists them in `vbaproject.toml`:

```txt
vba declare
```

To choose the libraries, or to update their files, add their names: `vba declare Scripting ADODB`. They
must be installed on the computer. Commit the files, so that the checks are the same everywhere.

### Why the command needs Windows

The command runs a PowerShell script, [`declare.ps1`](../../run-scripts/declare.ps1). It uses the GUID and
the version in `[references]` to find the library in the Windows registry, and then reads its type library
through COM. This is the same description that the Object Browser of the VBA editor shows. Excel is not
opened, and the code of the library is not run.

The registry and COM only exist on Windows, so the command stops with an error on other systems. The files
that it writes are plain text, and `vba build` reads them without the script or the library. Another computer
can use them as they are, such as a CI runner where the library is not installed.

### Write a file by hand

You can also write a file by hand or get it from someone else. A declaration file describes a library in a
language that is close to VBA, and its name ends with `.d.vba`. It is listed in `vbaproject.toml` with the
name of the library:

```toml
[references]
Scripting = { version = "1.0", guid = "{420B2830-E718-11CF-893D-00A0C9054228}" }

[declarations]
Scripting = "declarations/Scripting.d.vba"
```

The file is only for the checks, so it is never added to the built file.

The [format](../design/library-declarations.md) is described in detail. A file can be incomplete: what it
does not say never causes a warning. For example, a class only reports unknown members if it has
`Attribute Lib_Closed = True`, and undeclared names are only checked if all the files of the project have
it too.

## Share the files of a library

A package can have a `[declarations]` section too, and projects can then use its files. Since they are
not needed in a release, the package can be a development dependency:

```toml
[dev-dependencies]
scripting-declarations = { path = "../scripting-declarations" }
```

The package can also be in a public GitHub repository, see
[`[dependencies]`](../../README.md#dependencies).

## Which file is used

vbapm looks for a file with the GUID of the reference (`Attribute Lib_Guid`): first in the project, then
in its dependencies, then in its own files. Its version (`Attribute Lib_Version`) must have the same major
number as the reference and at least the same minor number. Otherwise, the library is not known.

A reference to another VBA project (`peer = true`) has no GUID. Its file is found by the name of the
reference, and must not have a GUID either.

## When undeclared names are not checked

- A library is not known, or its file has a mistake, which the build shows.
- The names of all the sheets are not known. They come from the files of the target, so this is the case
  for a new workbook (`vba build --target xlsm` without a target in `vbaproject.toml`).

## On a Mac

vbapm uses the same files on a Mac, with the 2 functions that only exist there: `AppleScriptTask` and
`GrantAccessToMultipleFiles`. The code in `#If Mac Then` is checked instead of the code for Windows.

The files describe Excel for Windows, so code that uses something that is missing in Excel for Mac has no
warning. `vba declare` needs Windows, but the files that it writes can be used on a Mac.
