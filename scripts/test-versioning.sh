#!/usr/bin/env bash
# Regression tests for GitVersion.yml and scripts/release-version.sh,
# run against a throw-away git repository.
set -euo pipefail

root="$(cd "$(dirname "$0")/.." && pwd)"

# The throw-away repository has no remote; GitVersion's build-server mode (detected from
# GITHUB_ACTIONS) requires one. Unset it so these tests run GitVersion in local mode.
unset GITHUB_ACTIONS
work="$(mktemp -d)"
trap 'rm -rf "$work"' EXIT
failures=0

check() {
  local description="$1" expected="$2" actual="$3"

  if [ "$actual" = "$expected" ]; then
    echo "ok   $description -> $actual"
  else
    echo "FAIL $description -> expected [$expected], got [$actual]"
    failures=$((failures + 1))
  fi
}

release() {
  "$root/scripts/release-version.sh" 2> /dev/null | tr '\n' ' ' | sed 's/ $//' || echo "FAIL"
}

commit() { git commit -q --allow-empty -m "$1"; }

# Each bump case starts from the same baseline tag.
bump_from_tag() {
  local message="$1" expected="$2"

  git reset -q --hard v3.22.0
  commit "$message"
  check "after v3.22.0: $(printf '%s' "$message" | tr '\n' ' ')" "version=$expected resume=false" "$(release)"
}

cp "$root/GitVersion.yml" "$root/dotnet-tools.json" "$root/global.json" "$work/"
cd "$work"
git init -q -b main
git config user.email test@example.com
git config user.name test
git config commit.gpgsign false
git config tag.gpgsign false
git add .
git commit -q -m "chore: init"
git tag v3.22.0

check "HEAD already tagged" "version=3.22.0 resume=true" "$(release)"

bump_from_tag "chore: c" 3.22.1
bump_from_tag "fix: c" 3.22.1
bump_from_tag "perf(eval): c" 3.22.1
bump_from_tag "feat: c" 3.23.0
bump_from_tag "feat(eval): c" 3.23.0
bump_from_tag "fix!: c" 4.0.0
bump_from_tag "feat(api)!: c" 4.0.0
bump_from_tag "refactor(foo.bar)!: c" 4.0.0
bump_from_tag $'fix: c\n\nBREAKING CHANGE: d' 4.0.0
bump_from_tag $'chore: c\n\n+semver: major' 4.0.0

# A tag that already exists on another commit must block the release.
git reset -q --hard v3.22.0
commit "fix: e"
git tag v3.22.1
git reset -q --hard v3.22.0
commit "fix: f"
check "tag exists on another commit" "FAIL" "$(release)"

# An annotated tag pointing to HEAD must set resume=true for the same version.
git tag -d v3.22.1 > /dev/null
git reset -q --hard v3.22.0
commit "fix: g"
git tag -a v3.22.1 -m "v3.22.1"
check "annotated tag on HEAD" "version=3.22.1 resume=true" "$(release)"

if [ "$failures" -gt 0 ]; then
  echo "$failures versioning test(s) failed"
  exit 1
fi

echo "All versioning tests passed"
