# Library declarations (`.d.vba`)

A declaration file describes the public parts of a library, such as the objects of Excel, without their
code. It is for VBA what a `.d.ts` file is for JavaScript: it lets a tool check code that uses the library
without the library itself.

This document describes the format. How vbapm will find and use the files is in the
[plan](../plans/PLAN-library-declarations.md). The reader is `parse_declarations` in
[`parser/vba-syntax`](../../parser/vba-syntax/src/parser/library.rs).

## Example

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
```

A file describes one library. It is in UTF-8, and its name ends with `.d.vba`.

## Content

| Declaration | Where | Meaning |
|---|---|---|
| `Attribute` | Anywhere, except in `Enum` and `Type` | See [Attributes](#attributes) |
| `Enum ... End Enum` | File | Constants with a type |
| `Type ... End Type` | File | A type with fields |
| `Alias A As B` | File | Another name of a type |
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
- **Events can have optional parameters.**

## Missing information

A file can be incomplete. This must never cause an error in the code that uses the library:

| Missing | Effect |
|---|---|
| `ByVal` or `ByRef` | The types of the arguments given by reference are not checked |
| `Lib_Closed` | Members that are not in the class are not reported |
| Type | `Variant`, like in VBA |
| Library, class or type | Names that are not found are not reported |

## Attributes

The ones that start with `VB_` are the same as in the modules that VBA exports. VBA has none for the
others, so they start with `Lib_`.

| Attribute | Where | Meaning |
|---|---|---|
| `VB_Name = "Excel"` | File | The name of the library |
| `Lib_Guid = "{...}"` | File | Its GUID, as in a reference |
| `Lib_Version = "1.9"` | File | The version that the file describes |
| `Lib_Closed = True` | `Class` | The class has no other members than the listed ones |
| `VB_Creatable = True` | `Class` | It can be used with `New` |
| `VB_PredeclaredId = True` | `Class` | The name of the class is also an object |
| `VB_GlobalNameSpace = True` | `Class` | Its members can be used without an object, such as `Range` in Excel |
| `Item.VB_UserMemId = 0` | `Class` | `Item` is the default member |
| `Item.VB_MemberFlags = "40"` | `Class`, `Module` | `Item` is hidden in the Object Browser |

The parser only reads the attributes. Their names and values are checked by the program that uses the
file.

## Mistakes

The parser accepts any text and gives the position of each mistake, as for a module. When several lines in
a row are wrong for the same reason, such as the body of a procedure, only the first one is reported.
