# Plan: install and upgrade dependencies

Status: proposed. Nothing is implemented yet.

## Goal

Dependencies can only be added by editing `vbaproject.toml`, and updated by deleting `vbaproject.lock`, which
updates all of them. Add two commands:

```txt
vba install owner/dictionary     Add a package from GitHub to the project
vba upgrade dictionary           Move one package to a newer commit or version
```

They are for all packages, including the [shared declarations](PLAN-shared-declarations.md).

## Summary

| Question | Suggestion |
|---|---|
| What are the names of the commands? | `vba install` and `vba upgrade` |
| Why not `vba update` for dependencies? | It already writes the VBA source in a built target |
| Where can packages come from? | Public GitHub repositories first |
| Which version does `install` choose? | The newest version tag, or the default branch if there is none |
| Does `upgrade` change `vbaproject.toml`? | Only with `--latest` |
| Do the other dependencies move? | No |
| Is Excel needed? | No |

## Names of the commands

`vba update` already writes the VBA source in a built target. A second meaning would be confusing:
`vba update` would change a workbook and `vba update dictionary` would change `vbaproject.lock`.

Today `vba update dictionary` ignores the name and updates the target. It should give an error instead:

```txt
"vba update" does not accept a name. It updates the VBA source in the built target.

To upgrade the dependency "dictionary", use "vba upgrade dictionary".
```

`vba add` stays for source files. `vba add owner/dictionary` is understood as a file path, so its help should
mention `vba install`.

## `vba install`

```txt
Usage: vba install [repository] [options]

Options:
  --tag=TAG           Use a tag
  --branch=BRANCH     Use the newest commit of a branch
  --commit=COMMIT     Use a commit
  --directory=PATH    Folder of the package in the repository
  --dev               Add to [dev-dependencies] instead of [dependencies]
```

`repository` is `owner/name` or `https://github.com/owner/name`. The options have the names of the keys in the
manifest.

### With a repository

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

### Without a repository

`vba install` downloads the dependencies of the project and writes the lockfile if it is missing or out of
date. This prepares a project to work offline, and is useful on a server without Excel.

## `vba upgrade`

```txt
Usage: vba upgrade [names...] [options]

Options:
  --latest     Also change the versions and the tags in vbaproject.toml
  --dry-run    Show what would change without writing it
```

Without a name, it upgrades all the dependencies. What happens depends on the dependency:

| In the manifest | `vba upgrade` | `vba upgrade --latest` |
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
- The dependencies of an upgraded package follow its new manifest. They only move if their locked version does
  not match anymore.
- The workbook does not change. The command ends with a reminder to run `vba build`.

## Changes in the code

| File | Change |
|---|---|
| `src/actions/install-dependency.ts` | New |
| `src/actions/upgrade-dependencies.ts` | New |
| `src/bin/vbapm-install.ts`, `src/bin/vbapm-upgrade.ts`, `src/bin/vbapm.ts` | New commands and the help |
| `src/bin/vbapm-update.ts` | Refuse a name |
| `src/project.ts` | Let `loadProject` receive a changed manifest and the names to upgrade. These are resolved again even if the lockfile is valid |
| `src/resolve` | Keep the locked versions of the other packages, see below |
| `src/sources/git-source.ts` | Read a package without knowing its name, and list the packages of a repository |
| `src/utils/git.ts` | List the tags of a repository, with `listServerRefs` as in `findCommit` |
| `src/actions/build-project.ts` | Move the part that writes the lockfile to a function that the commands share |

### Locked versions of registry packages

The commit of a GitHub package is kept when another dependency changes. The version of a registry package is
not. `Resolver` receives the locked packages and stores them in `preferred`, but neither solver reads it:
`getMatching` in `latest-solver.ts` always takes the newest version. Adding one dependency can move all the
registry packages.

`getMatching` should use the preferred version when it is in the range and its name is not one to upgrade.
This must come first, since both commands promise that the other packages do not move. It is also useful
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
2. **`vba install <repository>`** and the error of `vba update <name>`.
3. **`vba install`** without a repository.
4. **`vba upgrade`** with `--dry-run`.
5. **`--latest`.**
6. **`vba declare`** uses the same function as `vba install` to add its packages, in step 4 of the
   [plan for the declarations](PLAN-shared-declarations.md).

Steps 1 and 2 can be one pull request, and steps 3 to 5 another one. Each updates the README and the changelog.

## Tests

- Choice of the version: several tags, tags that are not versions, pre-releases and no tag
- The manifest: a new section, an existing one, `--dev`, comments, a name with a `/` and the same package twice
- The same name from another repository, a wrong folder and a repository with several packages
- No change in both files after an error
- `vba upgrade dictionary` does not move the other packages, for GitHub and registry packages
- Each row of the table above, with and without `--latest`
- `--dry-run` writes nothing
- `vba update dictionary` gives the error
- An end-to-end test that installs a package from a public repository and builds the project

## Open questions

1. Should `vba upgrade` be another word? `upgrade` is close to `update`, but the error above helps, and it is
   the usual word of other package managers. Suggestion: keep it.
2. Should `vba install` accept registry packages, such as `vba install dictionary@^1.4`? A name such as
   `vba-tools/dictionary` looks like a repository on GitHub, so it would need a prefix such as `registry:`.
   Suggestion: later, with the [registry migration](../design/registry_migration.md).
3. Should `owner/name#v1.0.0` be accepted as a short form of `--tag`? It does not say if it is a tag, a branch or
   a commit. Suggestion: later, if people ask for it.
4. Should there be a `vba remove <name>` command? Suggestion: yes, after these two. It is small, since it only
   changes the manifest and the lockfile.
