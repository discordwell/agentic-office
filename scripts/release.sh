#!/bin/sh
# Builds the release of the plugin's version into release/v<version>/: ao for each platform over Node's official
# binaries (cli/build/build.ts --target, each archive checked against its SHA-256 in pnpm-lock.yaml), the two macOS
# ones signed ad hoc, each compressed to a .gz; the notices a release carries beside them, the plugin's table of the
# .gz files' release URLs and the executables' own SHA-256s (written into plugin/skills/office/scripts/release.txt),
# the library package (agentic-office-<version>.tgz, scripts/library.ts), and SHA256SUMS. The executables themselves
# stay in release/build/. Run after pnpm install.
# The signing tool is codesign on macOS; elsewhere rcodesign, fetched and checked against the SHA-256 pinned here.
set -eu
root=$(cd "$(dirname "$0")/.." && pwd)
cd "$root"
node=node_modules/.bin/node
[ -x "$node" ] || node=node
version=$("$node" -p 'require("./plugin/.claude-plugin/plugin.json").version')
[ "$version" = "$("$node" -p 'require("./package.json").version')" ] \
  || { echo "release: package.json and plugin/.claude-plugin/plugin.json name different versions" >&2; exit 2; }
[ "$version" = "$("$node" -p 'require("./plugin-check/.claude-plugin/plugin.json").version')" ] \
  || { echo "release: plugin/ and plugin-check/ name different versions in .claude-plugin/plugin.json" >&2; exit 2; }
url=https://github.com/discordwell/agentic-office/releases/download/v$version
out=release/v$version
build=release/build
[ ! -e "$out" ] || { echo "release: $out exists: remove it first" >&2; exit 2; }
platforms="darwin-arm64 darwin-x64 linux-arm64 linux-x64 win32-x64"
named() { case $1 in win32-*) echo "ao-$1.exe" ;; *) echo "ao-$1" ;; esac; }
sha() { (sha256sum "$1" 2> /dev/null || shasum -a 256 "$1") | cut -d' ' -f1; }

set --
for p in $platforms; do set -- "$@" --target "$p"; done
"$node" cli/build/build.ts "$build" "$@"
mkdir -p "$out"

# macOS runs an executable whose code changed only with a signature; an ad hoc one is enough.
if [ "$(uname -s)" = Darwin ]; then
  sign() { codesign --sign - --force "$1"; }
else
  case "$(uname -m)" in
    x86_64) triple=x86_64-unknown-linux-musl pin=dbe85cedd8ee4217b64e9a0e4c2aef92ab8bcaaa41f20bde99781ff02e600002 ;;
    aarch64 | arm64) triple=aarch64-unknown-linux-musl pin=4af92c87ddf52f5f2d1258a3b4e56c7dcb8f1b2468df744976c5f139e031961f ;;
    *) echo "release: no rcodesign for $(uname -m)" >&2; exit 2 ;;
  esac
  tool=apple-codesign-0.29.0-$triple
  [ -f "$build/$tool.tar.gz" ] || curl -fsSL --proto =https -o "$build/$tool.tar.gz" \
    "https://github.com/indygreg/apple-platform-rs/releases/download/apple-codesign/0.29.0/$tool.tar.gz"
  got=$(sha "$build/$tool.tar.gz")
  if [ "$got" != "$pin" ]; then
    rm -f "$build/$tool.tar.gz"
    echo "release: $tool.tar.gz has SHA-256 $got, not $pin: not used" >&2
    exit 2
  fi
  tar -xzf "$build/$tool.tar.gz" -C "$build" "$tool/rcodesign"
  sign() { "$build/$tool/rcodesign" sign "$1"; }
fi
for p in darwin-arm64 darwin-x64; do sign "$build/ao-$p"; done

# With -n and from standard input, a .gz holds no name and no time: the same executable gives the same bytes.
for p in $platforms; do gzip -n -6 < "$build/$(named "$p")" > "$out/$(named "$p").gz"; done

# What NOTICE says a release carries beside the executables.
v=$("$node" --version)
tar -xzf "$build/node-$v-linux-x64.tar.gz" -O "node-$v-linux-x64/LICENSE" > "$out/node-LICENSE"
cp engine/runtime/node_modules/@ironcalc/wasm-xlsx/THIRD-PARTY-NOTICES.md "$out/ironcalc-THIRD-PARTY-NOTICES.md"
cp LICENSE NOTICE "$out/"

release=plugin/skills/office/scripts/release.txt
{
  grep '^#' "$release"
  for p in $platforms; do echo "$p $(sha "$build/$(named "$p")") $url/$(named "$p").gz"; done
} > "$release.new"
mv "$release.new" "$release"
# The library package, after the table, which it carries: built again from the commit that holds this table, it is
# the same bytes.
"$node" scripts/library.ts "$build"
cp "$build/agentic-office-$version.tgz" "$out/"

files=$(cd "$out" && ls)
for f in $files; do echo "$(sha "$out/$f")  $f"; done > "$out/SHA256SUMS"
cat "$out/SHA256SUMS"
echo "release: $out, and the table in $release"
