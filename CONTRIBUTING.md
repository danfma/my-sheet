# Contributing

## Commits

The version is derived from [Conventional Commits](https://www.conventionalcommits.org/) by
[GitVersion](https://gitversion.net/) (`GitVersion.yml`). Use `feat:`, `fix:`, `perf:`,
`refactor:`, `test:`, `chore:`, etc. A `feat:` bumps the minor version, `fix:`/`perf:` the patch;
`!:`, a `BREAKING CHANGE:` footer, or `+semver: major` bumps the major.

## Git hooks

Git hooks are managed by [Husky.Net](https://alirezanet.github.io/Husky.Net/) and install
themselves — the `Directory.Build.props` target runs `dotnet husky install` on the first restore,
so a fresh clone wires up `core.hooksPath` -> `.husky` with no manual step. Local tools
([CSharpier](https://csharpier.com/), GitVersion, Husky) are pinned in `dotnet-tools.json`.

- **pre-commit** — `dotnet csharpier check .` + `dotnet build` (Debug).
- **pre-push** — `dotnet csharpier check .` + `dotnet build` (Release) + both test suites.

Run `dotnet csharpier format .` to fix formatting. Bypass a hook when you must with `--no-verify`
(e.g. `git commit --no-verify`) or disable all hooks for a command with `HUSKY=0`.

## CI

`.github/workflows/ci.yml` runs on every push and pull request to `main`: it runs
`scripts/test-versioning.sh`, previews the next version with GitVersion, checks formatting
(`dotnet csharpier check .`), builds `Danfma.MySheet.slnx` (Release), and runs both test suites
(`Danfma.MySheet.Tests` and `Danfma.MySheet.Excel.Tests`). The .NET SDK is pinned in `global.json`.

## Releasing

Releases are **manual** and two-stage, without committing back to `main` or storing a PAT:

1. **Stage 1 (`pack`)** — `.github/workflows/release.yml` (`workflow_dispatch` on `main`,
   read-only token, `persist-credentials: false`) calculates the next stable version from
   Conventional Commits (`scripts/release-version.sh`), checks formatting, builds and tests
   `Danfma.MySheet.slnx`, packs `Danfma.MySheet` and `Danfma.MySheet.Excel` with
   `-p:Version=<version>`, and uploads the `packages` artifact. Nothing is tagged or published yet.
2. **Gate (`release` environment)** — GitHub pauses before `publish` awaiting required-reviewer
   approval on `main`. Rejecting aborts cleanly with zero side effects.
3. **Stage 2 (`publish`)** — Downloads `packages` (no checkout or build), creates tag `v<version>`
   on `main` via `GITHUB_TOKEN`, authenticates to NuGet.org via **Trusted Publishing** (OIDC — no
   long-lived API key), pushes both `.nupkg` packages, and creates the GitHub Release with generated
   notes.

`CHANGELOG.md` is kept as a historical record through `3.22.0`; releases from `3.22.1` onward
publish release notes on GitHub Releases (`--generate-notes`).

### One-time setup

1. **NuGet.org Trusted Publishing policy** — log into nuget.org → your username → **Trusted Publishing**
   → add a policy with:
   - Repository Owner: `danfma`
   - Repository: `my-sheet`
   - Workflow File: `release.yml` (file name only, no path)
   - Environment: `release` *(recommended once created below; an empty policy also accepts it)*

2. **GitHub `release` environment** — Settings → Environments → New environment named `release`:
   - Enable **Required reviewers** (e.g., `danfma`).
   - Set **Deployment branches and tags** to **Selected branches and tags** → `main`.

3. **`NUGET_USER` secret** — add secret `NUGET_USER` (on the repo or `release` environment) with
   your **nuget.org username (profile name)** — not your email. No `RELEASE_TOKEN` PAT is needed.

### Cutting a release

1. GitHub → **Actions → Release → Run workflow** (branch `main`).
2. After `pack` passes, review the calculated version and approve the `release` deployment.
3. If `publish` fails after creating the tag, re-running (`Re-run failed jobs` or re-running on the
   same `main` commit) detects `refs/tags/v<version>` on `HEAD` (`resume=true`) and resumes safely
   with `--skip-duplicate`.
