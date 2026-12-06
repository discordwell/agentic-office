#!/bin/sh
# The repository's own check, as on a clean clone: the install from the lockfile as it is, the type check, the tests,
# and the build of ao for this machine and for macOS on arm64 and of the library package. It needs pnpm, at the
# version that packageManager in package.json names; pnpm installs the Node.js that devEngines names.
set -eu
cd "$(dirname "$0")/.."
pnpm install --frozen-lockfile
pnpm run typecheck
pnpm test
pnpm run build
echo "check: install, type check, tests and build passed"
