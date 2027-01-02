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
| `vba install [package]` (new) | | Add a package, or download those of the project |
| `vba uninstall <names>` (new) | | Remove packages |
| `vba update [names]` (changed) | | Move packages to a newer commit or version |
| `vba build --vba-only` | Write the VBA source in a built target, as `vba update` does today | Includes the code of the dependencies |

```txt
vba install https://github.com/owner/dictionary     From GitHub
vba install dictionary                              From the default registry
vba install --registry=myreg dictionary             From another registry
vba install ../dictionary                           From a folder
vba update dictionary
vba uninstall dictionary
```

The commands for packages are for all of them, including the
[shared declarations](PLAN-shared-declarations.md).

## Summary

| Question | Decision or suggestion |
|---|---|
| How is a package from GitHub written? | With its full URL |
| What does a name alone mean? | A package of the default registry, as in `vbaproject.toml` |
| How are other registries added? | In a `[registries]` table. A registry can be online or in a folder |
| Where are local packages? | In the registry `local`: `VBAPM_PACKAGES`, or `.vba/packages` in the user folder |
| What is `@owner/package` for? | Reserved for the future registry of vbapm |
| What happens to the current `vba update`? | It becomes `vba build --vba-only`, in two releases |
| How does `vba remove` recognize a file? | By its extension, which is required |
| Which version does `install` choose? | The newest version tag, or the default branch if there is none |
| Does `update` change `vbaproject.toml`? | Only with `--latest` |
| Do the other dependencies move? | No |
| Is Excel needed? | No, except for `vba build --vba-only` |

## Where packages come from

The way a package is written says where it comes from, so the command never guesses:

| Written as | Source | In `vbaproject.toml` |
|---|---|---|
| `https://github.com/owner/name` | A repository on GitHub | `{ git = "https://github.com/owner/name", tag = "v1.0.0" }` |
| `dictionary` | The default registry | `"^1.0.0"` |
| `--registry=myreg dictionary` | The registry `myreg` | `{ version = "^1.0.0", registry = "myreg" }` |
| `./name`, `../name`, `C:\name`, `\\server\share\name` | This folder | `{ path = "../name" }` |
| `@owner/package` | The future registry of vbapm | To decide |
| `owner/name` | An error that suggests the full URL or `./owner/name` | |

`vba install @owner/package` gives an error that says that this registry is not available yet, so that the form
cannot get another meaning before then.

A package is only searched in one place. If it is not in the default registry but it is in `local`, the error
suggests `--registry=local`. The command never changes the source by itself, since another registry could have a
different package with the same name.

### Registries

`[registries]` in `vbaproject.toml` gives the address of each registry by name:

```toml
[registries]
myreg = 'G:\Common\VBA\packages'
team = '\\server\share\vba-packages'
vendor = './packages'
online = { index = "https://github.com/owner/registry", packages = "https://packages.example.com" }
```

Three entries always exist, and the table can replace them:

| Name | Without an entry in the table |
|---|---|
| `vba-blocks` | The index `https://github.com/vba-blocks/registry` and the packages `https://packages.vba-blocks.com` |
| `default` | `"vba-blocks"`, until vbapm has its own registry |
| `local` | The folder in the environment variable `VBAPM_PACKAGES`, or `~/.vba/packages` |

**`default`** is the name of another registry, or an address. The lockfile has the name of the registry that was
used, such as `vba-blocks`, so that a change of the default is noticed.

**Online registries** need two addresses today: a Git repository with the list of the versions, and the place of the
downloads. An `https` address alone is an error that explains this. It can be accepted once a registry has both at
the same address.

**Folders** can be written in these ways:

| Written as | Meaning |
|---|---|
| `'G:\Common\VBA\packages'` | A path. Single quotes are easier, since `\` must be doubled in double quotes |
| `'file:///G:\Common\VBA\packages'` | The same. Only the prefix is removed, so `%20` is not read as a space |
| `'\\server\share\packages'` or `'file://server/share/packages'` | A network folder |
| `'./packages'` | Relative to the folder of `vbaproject.toml` |
| `'~/.vba/packages'` | In the user folder, on all systems |
| `'%USERPROFILE%\.vba\packages'` | With an environment variable. If it is not defined, it is an error |

An environment variable lets each computer have its own address, such as `myreg = '%TEAM_PACKAGES%'`. The lockfile
only has the name of the registry, never its address.

Only the `[registries]` of the project are used. Those of its dependencies are ignored, so a package cannot change
where the others come from. If a dependency needs a registry that the project does not have, the error gives its name.

The names have letters, numbers, `-` and `_`. An unknown name is an error that lists the registries of the project.

### Registries in a folder

A person or a team can keep its packages in a folder, on the computer or on a network drive:

```txt
G:\Common\VBA\packages
  dictionary/vbaproject.toml              One version
  json/1.0.0/vbaproject.toml              Several versions
  json/1.1.0/vbaproject.toml
```

- **The version comes from the manifest** of the package. If it is not the name of its folder, or if the package
  has another name, the command gives an error.
- **If `dictionary/vbaproject.toml` exists,** the folders next to it are not read as versions.
- **The files are read in place,** as for a `path` dependency. They are not copied to the cache.
- **The lockfile keeps the version.** If it is no longer in the folder, the build stops and suggests
  `vba update dictionary`.
- **If the folder cannot be read,** such as a network drive that is not connected, the error shows its address and
  where it comes from. vbapm does not use another registry instead.

```txt
Package "dictionary" not found in the registry "local" (\\server\share\vba-packages, from VBAPM_PACKAGES).
```

Packages are added to the folder by copying them. A command to publish them there could come later.

### Cache of online registries

The cache uses only the name of the registry. Two projects can use the name `myreg` for different addresses, and the
second one would get the packages of the first. For all the registries except `vba-blocks`, the names of the folders
in the cache need a part that depends on the address.

### Other folders

A relative `path` already works. An absolute path or a network address does not: it is added to the end of the
project folder, such as `C:/work/app/C:/shared/dictionary`. Three places need a fix:

| Place | Problem |
|---|---|
| `parseDependency` | Joins the path to the project folder even if it is absolute |
| `toSource` in `src/lockfile/index.ts` | The same, for a package on another drive or on the network |
| `formatDependencies` | Writes an absolute path as a relative one |

`vba install` keeps the path as the user wrote it, but relative to the project when the command runs in another
folder. If it is absolute, a message says that it must exist on every computer, and suggests a registry in a
folder. Paths are written with `/`, such as `//server/share/dictionary`, since `\` must be doubled in double quotes.

`PathSource` also has a missing `await`, so a folder that does not exist gives the error of a missing manifest.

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

It stays for source files. If its argument is a URL, starts with `@` or is a folder with a `vbaproject.toml`, it
stops before it creates a file:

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
Usage: vba install [package] [options]

Options:
  --dev               Add to [dev-dependencies] instead of [dependencies]
  --registry=NAME     Use a registry of the project instead of the default one

Options for a package from GitHub:
  --tag=TAG           Use a tag
  --branch=BRANCH     Use the newest commit of a branch
  --commit=COMMIT     Use a commit
  --directory=PATH    Folder of the package in the repository
```

The URL of a repository can end with `.git`. The address of a folder or a branch, with `/tree/`, gives an error
that suggests `--branch` and `--directory`. The options for GitHub have the names of the keys in the manifest, and
give an error with any other package. So does `--registry` with a URL or a path.

### With a package

1. **Choose the version.** On GitHub, without an option, use the newest tag that is a version, such as `v1.2.0`.
   Skip pre-releases such as `v2.0.0-beta`. If there is no such tag, use the default branch and say so. In a
   registry, use the newest version that is not a pre-release. For a path, there is nothing to choose.
2. **Read the manifest of the package,** after downloading the repository at this commit for GitHub. Its name is
   the name of the dependency, so the user does not write it.
3. **Check the project:**
   - The name is not in the manifest: add it.
   - It is there from the same place: change its version and keep its section.
   - It is there from another place: stop with an error that shows the current one.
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

### Without a package

`vba install` downloads the dependencies of the project and writes the lockfile if it is missing or out of
date. This prepares a project to work offline, and is useful on a server without Excel. Packages from a registry
in a network folder are not copied, so they still need the network.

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
| `version = "^1.0.0"`, also with `registry` | Newest version that matches | Newest version, and change the range |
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
| `src/actions/add-source.ts` | Refuse a URL, `@owner/package` and the folder of a package |
| `src/manifest/registries.ts` | New. Reads and checks `[registries]` |
| `src/sources/folder-source.ts` | New. Lists the versions of a registry in a folder |
| `src/sources/registry-source.ts` | Names in the cache that depend on the address |
| `src/config.ts`, `src/project.ts` | Add the registries of the project to those of `loadConfig`. This function already reads a `registry` table from the configuration of the user, which stays as it is |
| `src/env.ts` | Read `VBAPM_PACKAGES`. `env.packages` is already the cache of the registries, so it needs another name |
| `src/manifest/dependency.ts`, `src/lockfile/index.ts` | Absolute paths, see above |
| `src/sources/path-source.ts` | The missing `await` |
| `src/lockfile/is-lockfile-valid.ts` | Compare `registry` too. A dependency that moves to another registry with the same version keeps the old package |
| `src/actions/update-project.ts` | No change, `vba build --vba-only` uses it |
| `src/bin/vbapm-update.ts` | Update packages, and the error for the old use |
| `src/bin/vbapm-install.ts`, `src/bin/vbapm-uninstall.ts`, `src/bin/vbapm-remove.ts`, `src/bin/vbapm.ts` | New commands and the help |
| `src/bin/parse-args.ts` | Declare `--dev`, `--latest` and `--dry-run` as boolean. Otherwise `vba update --latest dictionary` reads the name as the value of `--latest` |
| `src/project.ts` | Let `loadProject` receive a changed manifest and the names to update. These are resolved again even if the lockfile is valid |
| `src/resolve` | Keep the locked versions of the other packages, see below |
| `src/sources/git-source.ts` | Read a package without knowing its name, list the packages of a repository, and refuse a package that depends on a registry in a folder by its name |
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
- A package from GitHub cannot name a registry that is in a folder, such as `local`, as it cannot have `path`
  dependencies. Otherwise it could use code that is on the computer.
- Everyone who can write in a shared folder can change the code of the projects that use it. The lockfile
  has the version but not the content, so a change without a new version is not noticed.
- The checks of `GitSource` also apply: paths in the archive, links and files outside the repository.

## Steps

1. **Keep the locked versions** of registry packages in the resolver.
2. **Absolute paths and network addresses** in `path`. This is a bug fix, and useful without the commands.
3. **`[registries]`** with `local` and the other folders. They can already be used by editing `vbaproject.toml`. Online
   registries can come later, with the change of the cache.
4. **`vba install <package>`** for registries, folders and GitHub, and the error of `vba add`.
5. **`vba update <names>`** with `--dry-run`, and the error for the old use.
6. **`vba uninstall` and `vba remove`.**
7. **`vba install`** without a package.
8. **`--latest`.**
9. **`vba declare`** uses the same function as `vba install` to add its packages, in step 4 of the
   [plan for the declarations](PLAN-shared-declarations.md).
10. **`vba update`** without a name updates all the packages, in the release after the one with step 5.

Steps 1 to 5 should be in the same release, so that a package that can be installed can also be updated. Each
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
- A `path` that is relative, absolute, on another drive and on the network, in the manifest and after the lockfile is
  read again
- `[registries]`: each way to write a folder, an unknown name, an undefined variable and an `https` address alone
- `default` and `local` with and without an entry in the table, and `local` with and without `VBAPM_PACKAGES`
- A registry in a folder: missing, with one and several versions, and with a wrong name or version
- `vbaproject.lock` never has the address of a folder. Another address does not change the lockfile
- A dependency that moves to another registry with the same version, and a change of `default`
- The `[registries]` of a dependency are ignored
- A package from GitHub that depends on `local` is refused
- Two online registries with the same name and different addresses do not share the cache
- `vba install dictionary` when only `local` has it gives the error that suggests `--registry=local`
- `vba update --latest dictionary` and `vba install --dev <url>` read the name and the URL
- `vba add` with a URL, `@owner/package` or the folder of a package gives the error and creates no file
- `vba install` with `owner/name`, `@owner/package` and an address with `/tree/`
- `vba remove`: each row of its table. The file stays on disk
- `vba uninstall` keeps a dependency that another package needs, and the locked versions of the others
- An end-to-end test that installs a package from a public repository and builds the project

## Open questions

1. Should `default` change once vbapm has its own registry? `dictionary = "^1"` in an existing project would then
   come from another place. Suggestion: no. The new registry has the names with `@owner/`, and the names without it
   stay on `vba-blocks`. See the [registry migration](../design/registry_migration.md).
2. Should a package from GitHub be allowed to have a name that starts with `@` in its manifest? It could be
   confused with a package of the registry. Suggestion: no, refuse it when it is installed.
3. Should `vba remove` have an option to also delete the file? Suggestion: later, if people ask for it.
4. Should `[registries]` also be accepted in a file for the user, for all the projects? A project that uses it would
   not build on another computer. Suggestion: later, since `local` and environment variables cover the main cases.
5. Should the lockfile have a checksum of the packages of a registry in a folder? It would show that the files
   changed without a new version, but every change during development would need `vba update`. Suggestion: later, and only for packages
   with a folder for each version.
6. Should `vba install dictionary@1.0.0` choose a version? Suggestion: yes, but after the first version of the
   command.
