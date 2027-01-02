# Plan: shared library declarations

Status: proposed.

## Goal

`vba build` needs a [declaration file](../guides/declarations.md) for each library in `[references]`. vbapm
includes the ones of the Office applications, and `vba declare` writes the others from the libraries that
are installed on a Windows computer.

Keep the files of common libraries, such as `Scripting` and `ADODB`, in a public repository:
[vbapm/declarations](https://github.com/vbapm/declarations). A project gets **only the files that it needs**,
with the command that already exists:

```txt
vba declare Scripting
```

## Summary

| Question | Suggestion |
|---|---|
| How does a project get a subset? | `vba declare` downloads one file for each library, not the whole repository |
| Where do the files go? | In `declarations/` in the project, as today. They are committed and listed in `[declarations]` |
| Does the build need the network? | No, only `vba declare` does |
| What if the repository does not have the library? | `vba declare` reads the one that is installed, as today |
| Does it need a registry? | No |
| What changes in the manifest? | Nothing |

## Why not a package

A package with a `[declarations]` section already works, but it is not a good way to share these files for
now:

- **It cannot be downloaded.** `git` dependencies are in the manifest format but are not implemented, and
  the default registry is still the one of vba-blocks. See the
  [registry migration](../design/registry_migration.md). Only `path` works.
- **It has no subset.** A single package with all the libraries is downloaded as a whole. The checks only
  use the files that match a reference, but each project would still depend on all of them. One package for
  each library avoids this, but each one then needs its own manifest, versions and releases.

Packages stay useful for a library that comes with VBA code: the package can describe the references that
its own code uses. Nothing in this plan prevents one package for each library later, once a registry exists.

## The repository

```txt
index.json
libraries/
  ADODB/6.1.d.vba
  MSXML2/3.0.d.vba
  MSXML2/6.0.d.vba
  Scripting/1.0.d.vba
  VBScript_RegExp_55/5.5.d.vba
```

A name is not enough to find a library: `MSXML2` is the name of both versions 3.0 and 6.0, and some versions
of `ADODB` have another GUID. `index.json` therefore lists the GUID and the version of each file:

```json
{
	"libraries": [
		{
			"name": "Scripting",
			"guid": "{420B2830-E718-11CF-893D-00A0C9054228}",
			"version": "1.0",
			"path": "libraries/Scripting/1.0.d.vba",
			"sha256": "..."
		}
	]
}
```

A script writes the index from the attributes of the files, so nobody edits it by hand.

### First libraries

`Scripting`, `ADODB`, `MSXML2` and `VBScript_RegExp_55`. Their current files take 194 kB together. Others,
such as `Outlook`, `VBIDE` and `WinHttp`, can follow when somebody needs them.

### Checks of the repository

Its CI refuses a change when:

- vbapm finds a mistake in a file
- two files have the same GUID and version, or the folder does not match the attributes
- `index.json` is not up to date

### Content of the files

The files contain the names, the types and the values that a library exposes to any program. Most of them are
written by `vba declare`, and can then be corrected or completed by hand. Some type libraries also contain
descriptions. They are texts of the authors of the library, so the files must not copy them. Contributors can
write their own as comments, which the format already accepts.

## Changes in `vba declare`

For each library:

1. Download `index.json` once and look for the GUID with the same major version. Of the files with at least
   the minor version of the reference, take the lowest. The build only accepts such versions too.
2. Download this file, compare it with its `sha256` and write it in the project.
3. If the repository does not have it or cannot be reached, read the installed library on Windows. On other
   systems, show an error that says which libraries were not found.

The message says where each file comes from:

```txt
Described Scripting in declarations/Scripting.d.vba (from vbapm/declarations)
Described Acme in declarations/Acme.d.vba (from this computer)
```

The repository comes first so that everybody gets the same reviewed file. `vba declare --local` skips it, for
people who work offline or want exactly what is installed.

The command replaces a file when its library is named, and a file can contain changes made by hand. It should
only replace such a file with `--force`. A downloaded file has not changed if its `sha256` is in the index. To
recognize the other ones, the first line could contain the hash of the rest.

### Version of the format

vbapm reads a branch for each version of the format, starting with `v1`. A later format goes to `v2`, so the
versions of vbapm that only know `v1` continue to work. New libraries appear without a release of vbapm.

### Security

The files are text. They are only read by the checker, never run or added to the workbook. They also show in
the diff of the project before they are committed. The worst that a bad file can do is to cause wrong warnings
or hide correct ones, and neither stops a build.

`sha256` finds incomplete downloads. It does not protect against someone who can change the repository, since
the index is in the same place.

The request tells GitHub which files are downloaded. Names of libraries that are not in the repository, such
as internal ones, never leave the computer: they are only compared with the index.

## What it improves

Most projects that are built on Windows can already use `vba declare` for common libraries, since these come
with Windows. The repository helps with the rest:

- libraries that are not installed on the computer that writes the files
- people who prepare a project on a Mac or on Linux, for others who build it on Windows
- computers where PowerShell scripts are blocked
- files that are better than the generated ones, with corrections and descriptions

The checks use these files on a Mac too. They describe the libraries of Windows, so what is missing on a Mac
is not reported. Files for Mac could be added to the repository later, such as `libraries/Excel/1.9.mac.d.vba`.

## Steps

1. **Repository.** Add the 4 files, the script for the index, the CI, a license and a guide for
   contributors. It can already be used by copying a file by hand.
2. **Download.** Add it to `vba declare`, with `--local`. `src/utils/download.ts` must first check the status
   of the response: today, it saves the page of a 404 error as if it was the file.
3. **Protection of changes made by hand,** with `--force`.
4. **Documentation.** Update the guide, the README and the message of the build, which already says to run
   `vbapm declare`.

## Tests

- Selection in the index: same GUID with another major version, older and newer minor versions, same name with
  another GUID
- Only the files of the requested libraries are downloaded
- Error 404, wrong `sha256` and no network, with the installed library and without it
- `--local` never uses the network
- A file that was changed by hand is kept without `--force`
- An end-to-end test with a local server instead of GitHub

## Open questions

1. Should the files of `Word`, `PowerPoint`, `Access` and `DAO` move to this repository? vbapm would be
   smaller, by 1,616 kB or 188 kB compressed, but projects that reference them would need `vba declare`.
   Suggestion: keep them in vbapm.
2. Should `vba build` suggest updates when the repository has a better file? Suggestion: no, since the build
   should not need the network.
