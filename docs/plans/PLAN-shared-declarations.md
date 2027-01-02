# Plan: shared library declarations

Status: in progress. The files are ready for the repository and GitHub dependencies work. The next step is
to publish the packages.

## Goal

`vba build` needs a [declaration file](../guides/declarations.md) for each library in `[references]`. vbapm
includes the ones of the Office applications, and `vba declare` writes the others from the libraries that
are installed on a Windows computer.

Keep the files of common libraries, such as `Scripting` and `ADODB`, in a public repository:
[vbapm/declarations](https://github.com/vbapm/declarations). A project installs **only the ones that it
needs**, as normal dependencies:

```toml
[dev-dependencies]
scripting-declarations = { git = "https://github.com/vbapm/declarations", tag = "v1.0.0", directory = "libraries/Scripting" }
```

## Summary

| Question | Suggestion |
|---|---|
| How are the files installed? | As dependencies from GitHub |
| How does a project get a subset? | Each library is a small package in its own folder of the repository |
| Who writes the dependency? | `vba declare Scripting`, or the user by hand |
| What if the repository does not have the library? | `vba declare` writes the file from the installed library, as today |
| Does it need a registry? | No |
| Do the files stay in vbapm too? | Yes for now, see [below](#the-files-in-vbapm) |

## GitHub dependencies

The manifest format already had `git` with `branch`, `tag` or `rev`, and the README documented it. The lockfile
and the checks of the lockfile knew it too. Only `GitSource` was missing: it always threw an error that
mentioned a Professional Edition. It is now implemented, as described here.

This is useful for all packages and not only for declarations, since vbapm has no registry of its own yet.
See the [registry migration](../design/registry_migration.md).

### Behavior

1. **Find the commit.** Ask the repository which commit the `branch` or the `tag` is, with `listServerRefs` of
   `isomorphic-git`, which is already a dependency. It does not use the API of GitHub, which limits the number
   of requests. A `rev` is a commit already. It can be a short one.
2. **Download the repository at this commit,** as a zip file from GitHub, and extract it in the cache. The
   folder is named after the repository and the commit, so it never changes and several packages of the same
   repository share it. The archive contains its commit, which is compared with the expected one.
3. **Read the manifest** in `directory`, or at the root without it, for the version and the dependencies. The
   name must be the same as in `[dependencies]`.
4. **Write the commit in the lockfile,** next to the branch or the tag. The next builds use the same commit,
   without the network if it is in the cache. When another dependency changes, this commit is kept too. The
   default branch is `HEAD`:

```txt
source = "git+https://github.com/vbapm/declarations#tag=v1.0.0&rev=<commit>&directory=libraries%2FScripting"
```

### Changes in the code

| File | Change |
|---|---|
| `src/sources/git-source.ts` | New. Replaces the one in `src/professional` |
| `src/sources/extract-once.ts` | New. Extracts a package safely when several processes run, also for `RegistrySource` |
| `src/manifest/dependency.ts` | Add `directory`. Without `branch`, `tag` or `rev`, use the default branch of the repository instead of `master`. Keep the address as the user wrote it, and stop writing the name of the dependency inside its value |
| `src/lockfile/is-lockfile-valid.ts` | Compare `git` and `directory` too. A dependency that moved to another repository with the same tag kept the old one |
| `src/resolve` | Keep the locked commits. Show why a package cannot be found, instead of a general message about conflicts |
| `src/utils/download.ts` | Check the status of the response. The page of a 404 error was saved as if it was the file |
| `README.md` | Document `directory` and the limits |

### Limits of the first version

- **Only public repositories on GitHub.** Other addresses give a clear error. `isomorphic-git` can clone from
  other servers later.
- **No `path` dependencies inside a `git` package.** They would have to stay in the repository. They give an
  error.
- **Updates.** There is no command to move to the newest commit of a branch. Deleting `vbaproject.lock` does it
  for all the dependencies. See the [plan for the commands](PLAN-install-upgrade.md).
- **Two addresses for the same name.** The one in the project is used, without a message.
- **Conflicts.** When the newest versions of the registry packages do not work together, the second solver
  refuses packages that have `git` or `path` dependencies.

### Security

A package can contain VBA code that is added to the workbook, as with any package manager. The commit in the
lockfile means that the code only changes when the user updates it. A tag can be moved by its owner, but the
lockfile keeps the first commit.

The extraction must refuse files whose path leaves the folder of the package.

## The repository

```txt
index.json
libraries/
  ADODB/
    vbaproject.toml
    ADODB-6.1.d.vba
  MSXML2/
    vbaproject.toml
    MSXML2-3.0.d.vba
    MSXML2-6.0.d.vba
  Scripting/
    vbaproject.toml
    Scripting-1.0.d.vba
```

Each folder is a package with all the versions of a library. The build takes the file with the GUID and the
version of the reference, so the names in `[declarations]` only have to be different:

```toml
[package]
name = "msxml2-declarations"
version = "1.0.0"
authors = ["vbapm"]

[declarations]
MSXML2 = "MSXML2-6.0.d.vba"
MSXML2-3 = "MSXML2-3.0.d.vba"
```

`index.json` lists the GUID, the version and the path of each file, so that `vba declare` can find the package
of a reference. A name is not enough: `MSXML2` is the name of both versions 3.0 and 6.0, and some versions of
`ADODB` have another GUID. A script writes the index and the manifests, so nobody edits them by hand.

The tags are for the whole repository. `v1` is the version of the format: a later format uses `v2`, so the
versions of vbapm that only know `v1` continue to work.

### First libraries

`Scripting`, `ADODB`, `MSXML2` and `VBScript_RegExp_55`, and the 9 that vbapm includes. Others, such as
`Outlook`, `VBIDE` and `WinHttp`, can follow when somebody needs them.

### Checks of the repository

Its CI refuses a change when:

- vbapm finds a mistake in a file
- two files have the same GUID and version, or the folder does not match the attributes
- `index.json` or a manifest is not up to date

### Content of the files

The files contain the names, the types and the values that a library exposes to any program. Most of them are
written by `vba declare`, and can then be corrected or completed by hand. Some type libraries also contain
descriptions. They are texts of the authors of the library, so the files must not copy them. Contributors can
write their own as comments, which the format already accepts.

## The files in vbapm

vbapm keeps its 9 files in `src/vba/libraries` for now, so the checks work without the network and without a
dependency. The repository starts with a copy of them. A project can already replace one of them, since the
files of dependencies are used before the ones of vbapm.

They can be removed from vbapm once GitHub dependencies work and the repository is used. vbapm would still
have to include the ones that Excel adds to all the projects, for example by copying them from the repository
when it is built. Until then, a change must be made in both places.

## Changes in `vba declare`

For each library:

1. Find the newest `v1` tag of the repository and look for the GUID of the reference in its `index.json`, with
   the same major version and at least the same minor version.
2. Add the package to `[dev-dependencies]`, with this tag.
3. If the repository does not have it or cannot be reached, write a file from the installed library on
   Windows, as today. On other systems, show an error that says which libraries were not found.

```txt
Added scripting-declarations 1.0.0 to [dev-dependencies]
Described Acme in declarations/Acme.d.vba
```

`vba declare --local` skips the repository, for people who work offline or want exactly what is installed.

The names of libraries that are not in the repository, such as internal ones, never leave the computer: they
are only compared with the index.

## What it improves

Most projects that are built on Windows can already use `vba declare` for common libraries, since these come
with Windows. The repository helps with the rest:

- libraries that are not installed on the computer that writes the files
- people who prepare a project on a Mac or on Linux
- computers where PowerShell scripts are blocked
- files that are better than the generated ones, with corrections and descriptions

The checks use these files on a Mac too. They describe the libraries of Windows, so what is missing on a Mac
is not reported. Files for Mac could be added to the repository later.

## Steps

1. **Files.** Collect them with the script for the index, the checks, a license and a guide for
   contributors. Done, but not published yet.
2. **GitHub dependencies.** Implement `GitSource` with the changes above, in its own pull request. Done.
3. **Packages.** Add a manifest to each library, publish the repository and create its tag `v1.0.0`.
4. **`vba declare`.** Add the packages to the manifest, with `--local`.
5. **Documentation.** Update the guide, the README and the message of the build.
6. **Files in vbapm.** Decide if they can be removed.

## Tests

- GitHub dependencies: branch, tag, commit and default branch, with and without `directory`
- A missing repository, tag, folder or manifest, a wrong name and no network
- The lockfile keeps the commit when the branch or the tag moves, and is not used after a change of the
  repository or the folder
- Two packages of the same repository download it once, also when several processes run
- An archive with a path that leaves its folder is refused
- Selection in the index: same GUID with another major version, older and newer minor versions, same name with
  another GUID
- `vba declare` without the repository, with the installed library and without it
- An end-to-end test with public repositories

## Open questions

1. Should private repositories work, with a token such as `GITHUB_TOKEN`? Suggestion: later, since the files
   for the declarations are public.
2. Should there be a command to add any package, such as `vba install <repository>`? `vba add` only adds source
   files. Suggestion: yes, after step 2, since it is useful for all packages. See the
   [plan for the commands](PLAN-install-upgrade.md).
