# Library declarations (`.d.vba`)

A declaration file describes the public parts of a library, such as the objects of Excel, without their
code. It is for VBA what a `.d.ts` file is for JavaScript: it lets a tool check code that uses the library
without the library itself.

This document describes the format. The [guide](../guides/declarations.md) explains how to add a file to a
project, and the [plan](../plans/PLAN-library-declarations.md) has the reasons behind the choices. The reader is `parse_declarations` in
[`parser/vba-syntax`](../../parser/vba-syntax/src/parser/library.rs).

## Example

```vb
Attribute VB_Name = "Scripting"
Attribute Lib_Guid = "{420B2830-E718-11CF-893D-00A0C9054228}"
Attribute Lib_Version = "1.0"
Attribute Lib_Closed = True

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
```

A file describes one library. It is in UTF-8, and its name ends with `.d.vba`.

## Content

| Declaration | Where | Meaning |
|---|---|---|
| `Attribute` | Anywhere, except in `Enum` and `Type` | See [Attributes](#attributes) |
| `Enum ... End Enum` | File | Constants with a type |
| `Type ... End Type` | File | A type with fields |
| `Alias A As B` | File | Another name of a type, for variables and parameters. `New` does not accept it |
| `Class ... End Class` | File | An object, with the members that code can use |
| `Module ... End Module` | File | Members that code can use without an object |
| `Sub`, `Function`, `Property` | `Class`, `Module` | Only the first line: no body and no `End Sub` |
| `Public A As B` | `Class`, `Module` | A variable |
| `Public ReadOnly A As B` | `Class`, `Module` | A variable that code can only read |
| `Const A As B = 1` | `Module` | A constant |
| `Event` | `Class` | An event |
| `Implements A` | `Class` | The class can be used as an `A` |

Comments and `#If` can be anywhere. Everything is public, so `Public` is only needed for variables.
`Private` and the others are refused, like `Option` and any other code.

## Differences from VBA

`Class`, `Module`, `Alias` and `ReadOnly` only exist in these files. A module does not accept them, and
they can still be used as names in VBA code.

- **Any word can be a name,** because libraries have members such as `Select` and parameters such as `To`.
  Some names need brackets:
  - `[As]`, `[Optional]`, `[ByVal]`, `[ByRef]` and `[ParamArray]`, when they are the name of a parameter.
    `[As]` needs them everywhere
  - a type with the name of a reserved word, after `As`
  - a name that VBA does not accept, such as `[_NewEnum]`
- **Any type can be `Any`,** for the ones that VBA cannot express. Nothing is checked about them.
- **The value of a constant is optional.** In `Enum`, a member without a value is the one before plus 1,
  like in VBA.
- **The value of a constant can have `ChrW`,** for what cannot be between quotes:
  `Const vbCrLf As String = ChrW(13) & ChrW(10)`.
- **A name can have the symbol of its type** when the library has two functions, such as `Left$` and
  `Left`. When there is only `Left$`, code can also use `Left`.
- **Events can have optional parameters.**

## Missing information

A file can be incomplete. This must never cause an error in the code that uses the library:

| Missing | Effect |
|---|---|
| `ByVal` or `ByRef` | The types of the arguments given by reference are not checked |
| `Lib_Closed` in a class | Members that are not in the class are not reported |
| `Lib_Closed` in the file | Names that are not found are not reported, in any library |
| Type | It can be anything, like `Any`. This differs from VBA, where it is `Variant` |
| Library | Names that are not found are not reported. Those of the libraries after it in the references are not checked without the name of their library, since the missing one can have the same |

Parameters that are not declared are mistakes, since `Function A` and `Function A()` have none.

## Attributes

The ones that start with `VB_` are the same as in the modules that VBA exports. VBA has none for the
others, so they start with `Lib_`.

| Attribute | Where | Meaning |
|---|---|---|
| `VB_Name = "Excel"` | File | The name of the library |
| `Lib_Guid = "{...}"` | File | Its GUID, as in a reference |
| `Lib_Version = "1.9"` | File | The version that the file describes |
| `Lib_Closed = True` | File | The library has no other names than the ones in the file |
| `Lib_Closed = True` | `Class` | The class has no other members than the listed ones |
| `VB_Creatable = True` | `Class` | It can be used with `New` |
| `VB_PredeclaredId = True` | `Class` | The name of the class is also an object |
| `VB_GlobalNameSpace = True` | `Class` | Its members can be used without an object, such as `Range` in Excel |
| `Item.VB_UserMemId = 0` | `Class` | `Item` is the default member |
| `Item.VB_MemberFlags = "40"` | `Class`, `Module` | `Item` is hidden in the Object Browser. Code can use it |
| `Item.VB_MemberFlags = "1"` | `Class`, `Module` | Code should not use `Item`, so nothing is checked about it |

`VB_MemberFlags` is a sum in hexadecimal: `"41"` is for both.

The parser only reads the attributes. Their names and values are checked by the program that uses the
file.

## Files of vbapm

`vba declare` writes the file of a library that is installed on the computer, with
[`declare.ps1`](../../run-scripts/declare.ps1). [`read-libraries.ps1`](../../parser/read-libraries.ps1) uses
the same script for the files in `src/vba/libraries`, and for the one of `Scripting` in the tests of the
checker. COM describes an object with several parts, which become one class:

- The members come from its main interface, and the events from another one.
- The name of the main interface, such as `_Worksheet`, becomes an `Alias` of the class.
- When several classes have the same interface, such as `TextBox` and `TextBox2`, the other ones become an
  `Alias` too, unless they can be created with `New`.

## Mistakes

The parser accepts any text and gives the position of each mistake, as for a module. When several lines in
a row are wrong for the same reason, such as the body of a procedure, only the first one is reported.
