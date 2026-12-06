#!/bin/sh
# Builds ao from this tree for this machine and points the skill's launcher at it, so a person who builds from
# source installs the plugin from this folder with no published release. dist/ gets the bundle and the
# executable; in plugin/skills/office/scripts/release.txt, this platform's line names the executable's SHA-256 and
# path in place of the release's. Run after pnpm install; `git checkout` of release.txt goes back to the release.
set -eu
root=$(cd "$(dirname "$0")/.." && pwd)
cd "$root"
node=node_modules/.bin/node
[ -x "$node" ] || node=node
"$node" cli/build/build.ts "$root/dist"
case "$(uname -s)-$(uname -m)" in
  Linux-x86_64) platform=linux-x64 ;;
  Linux-aarch64 | Linux-arm64) platform=linux-arm64 ;;
  Darwin-arm64) platform=darwin-arm64 ;;
  Darwin-x86_64) platform=darwin-x64 ;;
  *) echo "build-local: no build for $(uname -s) $(uname -m)" >&2; exit 2 ;;
esac
exe="$root/dist/ao-$platform"
[ -x "$exe" ] || { echo "build-local: the build made no $exe" >&2; exit 2; }
# macOS runs an executable whose code changed only with a signature; an ad hoc one is enough on this machine.
if [ "$(uname -s)" = Darwin ]; then codesign --sign - --force "$exe"; fi
sha=$( (sha256sum "$exe" 2> /dev/null || shasum -a 256 "$exe") | cut -d' ' -f1)
release=plugin/skills/office/scripts/release.txt
{ grep -v "^$platform " "$release" || true; echo "$platform $sha $exe"; } > "$release.new"
mv "$release.new" "$release"
echo "ao for $platform: $exe, SHA-256 $sha, named in $release"
