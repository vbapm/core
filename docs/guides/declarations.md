# Library declarations

`vba build` shows a warning for the code that VBA cannot compile:

```txt
WARN: VBA cannot compile the code of these source files:

  src/Report.bas:12:5: `Totl` is not declared
```

To find a name that does not exist, it must know all the names that do. vbapm knows the libraries that
Excel adds to each project: `VBA`, `Excel`, `stdole` and `Office`, and `MSForms` when the project has a
form or its reference. For any other library in `[references]`, the build shows this message:

```txt
Undeclared names are not checked, because vbapm does not know what these libraries contain: Scripting.
```

The other checks, such as the syntax and the arguments of your own procedures, still work. To check
everything, add a declaration file for each library in the message.

## Add a declaration file

A declaration file describes a library in a language that is close to VBA, and its name ends with
`.d.vba`. List it in `vbaproject.toml` with the name of the library:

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
scripting-declarations = "^1"
```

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
- On a Mac, where the libraries differ from the ones that vbapm describes.
