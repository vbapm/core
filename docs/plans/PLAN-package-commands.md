# Plan: commands for packages

Status: proposed. Nothing is implemented yet.

## Goal

Dependencies can only be added by editing `vbaproject.toml`, and updated by deleting `vbaproject.lock`, which
updates all of them. vbapm manages both the files of a project and its packages, so each command must say
clearly which of the two it changes:

| Command | Project | Packages |
|---|---|---|
| `vba add <file>` | Add a source file | |
| `vba remove <file>` (new) | Remove a source file | |
| `vba install [url]` (new) | | Add a package, or download those of the project |
| `vba uninstall <names>` (new) | | Remove packages |
| `vba update [names]` (changed) | | Move packages to a newer commit or version |
| `vba build --vba-only` | Write the VBA source in a built target, as `vba update` does today | Includes the code of the dependencies |

```txt
vba install https://github.com/owner/dictionary
vba update dictionary
vba uninstall dictionary
```

The commands for packages are for all of them, including the
[shared declarations](PLAN-shared-declarations.md).

## Summary

| Question | Decision or suggestion |
|---|---|
| How is a package from GitHub written? | With its full URL |
| What is `@owner/package` for? | Reserved for the future registry of vbapm |
| What happens to the current `vba update`? | It becomes `vba build --vba-only`, in two releases |
| How does `vba remove` recognize a file? | By its extension, which is required |
| Which version does `install` choose? | The newest version tag, or the default branch if there is none |
| Does `update` change `vbaproject.toml`? | Only with `--latest` |
| Do the other dependencies move? | No |
| Is Excel needed? | No, except for `vba build --vba-only` |

## Names of packages

| Written as | Meaning |
|---|---|
| `https://github.com/owner/name` | A repository on GitHub |
| `@owner/package` | A package of the registry, later |
| `owner/name` | An error that suggests the full URL |

`vba install @owner/package` gives an error that says that the registry is not available yet, so that the form
cannot get another meaning before then.

## `vba update`: a change in two releases

Today `vba update` writes the VBA source in a built target. `vba build --vba-only` already does the same with
the same options, so nothing is lost. A script that still calls `vba update` must not update packages and leave
its workbook outdated without an error, so the change takes two releases:

| | First release | Next release |
|---|---|---|
| `vba update dictionary` | Updates this package | The same |
| `vba update` | Error that suggests `vba build --vba-only` | Updates all the packages |
| `--target`, `--addin`, `--release`, `--open` or `--background` | The same error, also with a name | The same error |

```txt
"vba update" now updates packages, and needs their names in this version.

To write the VBA source in the built target, use "vba build --vba-only".
```

The error is listed as a breaking change in the changelog of both releases.

## `vba add`

It stays for source files. If its argument is a URL or starts with `@`, it stops before it creates a file:

```txt
"https://github.com/owner/dictionary" is a package, and "vba add" only adds source files.

To add a package, use "vba install https://github.com/owner/dictionary".
```

For `@owner/package`, the error also names `vba install`. Today `vba add @owner/package` creates the file
`@owner/package.bas`. A file in such a folder can still be added with `./@owner/package.bas`.

`vba add owner/dictionary` keeps its meaning, the file `owner/dictionary.bas`.

## `vba remove`

```txt
Usage: vba remove <file>

  vba remove Module1.bas
  vba remove src/queries/Sales.pq
```

It removes the entry of a source file from `[source.files]` or `[dev-src]`. The file stays on disk, and the
command says so.

A package and a source file can have the same name. This is not a conflict: a package `dictionary` can be used
next to a file `dictionary.bas`. Only two modules with the same name are, and `vba build` already refuses them.
So the extension decides, and the command never guesses:

| Argument | Result |
|---|---|
| `dictionary.bas` | Removes the entry of this file, even if there is a package `dictionary` |
| `dictionary`, which is a package | Error that suggests `vba uninstall dictionary` |
| `Module1`, which is a source file | Error that suggests `vba remove Module1.bas` |
| A name that is neither | Error |
| A URL or `@owner/package` | Error that suggests `vba uninstall` |
| A file name used in several folders | Error that lists the paths |
| A file that only matches a wildcard, such as `src/*.bas` | Error, since it has no entry of its own. The file must be deleted or moved |

If both a package and a source file match a name without an extension, the error gives both commands.

## `vba install`

```txt
Usage: vba install [url] [options]

Options:
  --tag=TAG           Use a tag
  --branch=BRANCH     Use the newest commit of a branch
  --commit=COMMIT     Use a commit
  --directory=PATH    Folder of the package in the repository
  --dev               Add to [dev-dependencies] instead of [dependencies]
```

`url` is the full address of the repository, such as `https://github.com/owner/name`, with or without `.git`.
The address of a folder or a branch, with `/tree/`, gives an error that suggests `--branch` and `--directory`.
The options have the names of the keys in the manifest.

### With a URL

1. **Choose the version.** Without an option, use the newest tag that is a version, such as `v1.2.0`. Skip
   pre-releases such as `v2.0.0-beta`. If there is no such tag, use the default branch and say so.
2. **Download the repository** at this commit and read the manifest of the package. Its name is the name of the
   dependency, so the user does not write it.
3. **Check the project:**
   - The name is not in the manifest: add it.
   - It is there with the same repository and folder: change its version and keep its section.
   - It is there with another source: stop with an error that shows the current one.
4. **Resolve all the dependencies** before anything is written. If one cannot be found, `vbaproject.toml` and
   `vbaproject.lock` do not change.
5. **Write `vbaproject.toml`,** then `vbaproject.lock`.

```txt
Added dictionary 1.4.0 to [dependencies] (tag v1.4.0, commit 06b6c45)
```

If there is no manifest at the root of the repository, the error lists the folders that have one. The
repository is already downloaded, so this does not need another request:

```txt
No vbaproject.toml found at the root of https://github.com/vbapm/declarations.

Choose one of its packages with --directory:
  libraries/ADODB
  libraries/Scripting
```

### Without a URL

`vba install` downloads the dependencies of the project and writes the lockfile if it is missing or out of
date. This prepares a project to work offline, and is useful on a server without Excel.

## `vba uninstall`

```txt
Usage: vba uninstall <names...>
```

It removes packages from `[dependencies]` or `[dev-dependencies]`, then from `vbaproject.lock` with the
dependencies that nothing else needs.

- A name that is not a dependency of the project is an error that lists the names. Nothing is removed.
- If the package is only used by another package, the error names that package.
- The name of a source file, such as `Module1.bas`, gives an error that suggests `vba remove`.
- The workbook does not change until the next `vba build`.

## `vba update` for packages

```txt
Usage: vba update [names...] [options]

Options:
  --latest     Also change the versions and the tags in vbaproject.toml
  --dry-run    Show what would change without writing it
```

Without a name, it updates all the dependencies, starting with the second release. What happens depends on the
dependency:

| In the manifest | `vba update` | `vba update --latest` |
|---|---|---|
| `version = "^1.0.0"` | Newest version that matches | Newest version, and change the range |
| `branch`, or only `git` | Newest commit of the branch | The same |
| `tag = "v1.0.0"` | Commit of this tag, in case it was moved | Newest version tag, and change `tag` |
| `tag = "stable"` | Commit of this tag | The same, since it is not a version |
| `rev` or `commit` | Nothing | Nothing |
| `path` | Nothing, it is always the current files | Nothing |

A tag or a commit is a choice of the user, so the command must not change it without `--latest`. It says when
there is something newer:

```txt
filesystem   1.0.0 (a1b2c3d) -> 1.1.0 (d4e5f6a)
dictionary   1.4.0, tag v1.4.0 (v1.5.0 is available, use --latest)
json         1.0.1, no change
```

- A name that is not a dependency of the project is an error that lists the names.
- The dependencies of an updated package follow its new manifest. They only move if their locked version does
  not match anymore.
- The workbook does not change. The command ends with a reminder to run `vba build`.

## Changes in the code

| File | Change |
|---|---|
| `src/actions/install-dependency.ts` | New |
| `src/actions/uninstall-dependencies.ts` | New |
| `src/actions/update-dependencies.ts` | New |
| `src/actions/remove-source.ts` | New |
| `src/actions/add-source.ts` | Refuse a URL and `@owner/package` |
| `src/actions/update-project.ts` | No change, `vba build --vba-only` uses it |
| `src/bin/vbapm-update.ts` | Update packages, and the error for the old use |
| `src/bin/vbapm-install.ts`, `src/bin/vbapm-uninstall.ts`, `src/bin/vbapm-remove.ts`, `src/bin/vbapm.ts` | New commands and the help |
| `src/bin/parse-args.ts` | Declare `--dev`, `--latest` and `--dry-run` as boolean. Otherwise `vba update --latest dictionary` reads the name as the value of `--latest` |
| `src/project.ts` | Let `loadProject` receive a changed manifest and the names to update. These are resolved again even if the lockfile is valid |
| `src/resolve` | Keep the locked versions of the other packages, see below |
| `src/sources/git-source.ts` | Read a package without knowing its name, and list the packages of a repository |
| `src/utils/git.ts` | List the tags of a repository, with `listServerRefs` as in `findCommit` |
| `src/actions/build-project.ts` | Move the part that writes the lockfile to a function that the commands share |
| `tests/update.e2e.ts`, `tests/power-query.e2e.ts` | Use `build --vba-only` |
| `README.md`, `docs/design/vba-update-command.md` | Describe the new meaning, and `vba build --vba-only` |

### Locked versions of registry packages

The commit of a GitHub package is kept when another dependency changes. The version of a registry package is
not. `Resolver` receives the locked packages and stores them in `preferred`, but neither solver reads it:
`getMatching` in `latest-solver.ts` always takes the newest version. Adding one dependency can move all the
registry packages.

`getMatching` should use the preferred version when it is in the range and its name is not one to update.
This must come first, since the commands promise that the other packages do not move. It is also useful
without them.

### Writing the manifest

`writeManifest` patches the existing file, so comments and the order of the entries stay. The tests must cover
names with a `/`, which need quotes, and a file without a `[dependencies]` section. `commit` must stay `commit`
and not become `rev`.

## Security

- `vba install` only downloads and extracts files. It must never run code of a package, so there are no
  installation scripts.
- The code of a package runs when the user runs it in the workbook. `vba install` shows the repository and the
  commit, so that they can be reviewed first.
- The checks of `GitSource` also apply: paths in the archive, links and files outside the repository.

## Steps

1. **Keep the locked versions** of registry packages in the resolver.
2. **`vba install <url>`** and the error of `vba add`.
3. **`vba update <names>`** with `--dry-run`, and the error for the old use.
4. **`vba uninstall` and `vba remove`.**
5. **`vba install`** without a URL.
6. **`--latest`.**
7. **`vba declare`** uses the same function as `vba install` to add its packages, in step 4 of the
   [plan for the declarations](PLAN-shared-declarations.md).
8. **`vba update`** without a name updates all the packages, in the release after the one with step 3.

Steps 1 to 3 should be in the same release, so that a package that can be installed can also be updated. Each
step updates the README and the changelog.

## Tests

- Choice of the version: several tags, tags that are not versions, pre-releases and no tag
- The manifest: a new section, an existing one, `--dev`, comments, a name with a `/` and the same package twice
- The same name from another repository, a wrong folder and a repository with several packages
- No change in both files after an error
- `vba update dictionary` does not move the other packages, for GitHub and registry packages
- Each row of the table above, with and without `--latest`
- `--dry-run` writes nothing
- `vba update` without a name, and with each of the old options, gives the error and changes no file
- `vba update --latest dictionary` and `vba install --dev <url>` read the name and the URL
- `vba add` with a URL or `@owner/package` gives the error and creates no file
- `vba install` with `owner/name`, `@owner/package` and an address with `/tree/`
- `vba remove`: each row of its table. The file stays on disk
- `vba uninstall` keeps a dependency that another package needs, and the locked versions of the others
- An end-to-end test that installs a package from a public repository and builds the project

## Open questions

1. Should the registry packages of today be accepted by `vba install`? Their names have no `@`, such as
   `dictionary`. Suggestion: no, wait for the [registry migration](../design/registry_migration.md) and
   `@owner/package`. They can still be added by editing `vbaproject.toml`.
2. Should a package from GitHub be allowed to have a name that starts with `@` in its manifest? It could be
   confused with a package of the registry. Suggestion: no, refuse it when it is installed.
3. Should `vba remove` have an option to also delete the file? Suggestion: later, if people ask for it.
