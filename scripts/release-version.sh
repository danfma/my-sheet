#!/usr/bin/env bash
# Calculates the next stable release version and enforces the tag guard.
# Prints "version=<semver>" and "resume=<true|false>" (GITHUB_OUTPUT format) on success.
#   resume=true  -> v<version> already points to HEAD (a previous run tagged it before finishing).
# Fails when:
#   - v<version> exists on another commit.
set -euo pipefail

version="$(dotnet gitversion --no-cache --no-fetch -v MajorMinorPatch)"
resume=false

if git rev-parse -q --verify "refs/tags/v$version" > /dev/null; then
  if [ "$(git rev-parse "v$version^{commit}")" != "$(git rev-parse HEAD)" ]; then
    echo "::error::v$version already exists on another commit" >&2
    exit 1
  fi

  resume=true
fi

echo "version=$version"
echo "resume=$resume"
