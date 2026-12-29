# Encoding check

`vba build` stops with this error when a source file does not look like it is saved in the
encoding declared for it in `vbaproject.toml`:

```txt
The content of these source files does not match their declared encoding:

  src/Greeting.bas:2
    Declared as "windows-1252" in [source].
    It is saved as "utf-8".
```

Without this check, characters such as `é` would be garbled in the built file.

Most of the time, an editor, a coding agent or another tool has saved the file in another
encoding. The check can also be wrong about a correct file, so look at the file before you
change anything.

## Check the file

1. Open the file in its **declared** encoding. In Visual Studio Code, select the encoding in
   the status bar, then **Reopen with Encoding**.
2. Go to the line shown in the error and look at the characters that are not plain English
   letters, such as accents, symbols or emoji.
3. Look at the recent changes of the file, for example with `git diff`. Accented characters
   that changed on lines nobody edited mean that a tool converted the file.

If the characters are garbled, for example `Ã©` instead of `é`, the file needs to be fixed. If
they are all as intended, the file is correct.

## Fix the file

Use one of these solutions:

- **Restore it** from version control if a tool damaged it, then make your changes again. This is
  the only solution if the file contains `�`, since the original characters are lost.
- **Save it in its declared encoding.** In Visual Studio Code, use **Reopen with Encoding** with
  the encoding the file is really in, then **Save with Encoding** with the declared one.
- **Declare its actual encoding** if you want to keep the file as it is. The error shows the
  entry to add:

  ```toml
  [source.files]
  Greeting = { path = "src/Greeting.bas", encoding = "utf-8" }
  ```

If some lines are saved as UTF-8 and others are not, restore the file or retype the garbled
characters, then save the whole file in one encoding.

## Accept a correct file

Some correct files look like another encoding. For example, code that repairs garbled text can
contain `Ã©` on purpose, which is also how `é` looks when UTF-8 is read as `windows-1252`.

After checking such a file, set `verify-encoding = false` on its entry:

```toml
[source.files]
RepairText = { path = "src/RepairText.bas", encoding = "windows-1252", verify-encoding = false }
```

> **Warning:** Do not use this setting to make the build pass after a tool has changed the file.
> The garbled characters would end up in the built file. If you are a coding agent, ask the user
> to confirm that the file is correct first.

- It works on a single file or on a wildcard entry, in `[source.files]` and `[dev-src]`. The
  entry of a single file takes precedence.
- It cannot be set under `[source]` for the whole project.
- It also hides the warnings about files that only might be in another encoding.

The build still stops if the content cannot be right, whatever this setting is:

- The file contains bytes that do not exist in its declared encoding.
- The file starts with the byte order mark (BOM) of another encoding.
- The file is saved as UTF-16 without a BOM.
- The file is declared as `ascii` but contains other characters.
