// ao as its build makes it, for a test that starts ao as a process: a start of the bundle costs a fifth of a start from
// the source, which strips and links some two thousand modules. The bundle is made once for the source as it stands, by
// the first test that asks, and kept in node_modules/.cache for the next run on the same source.
import { spawnSync } from "node:child_process";
import { createHash } from "node:crypto";
import { existsSync, mkdirSync, readFileSync, readdirSync, renameSync, rmSync, statSync } from "node:fs";
import { join, resolve } from "node:path";

const REPO = resolve(import.meta.dirname, "../../..");
const KEPT = join(REPO, "node_modules/.cache/ao-tests");
/** What the bundle is made of: the packages of the workspace, the version in package.json, and what is installed. */
const PACKAGES = /^packages:\n((?: +- ".+"\n)+)/mu.exec(readFileSync(join(REPO, "pnpm-workspace.yaml"), "utf8"))?.[1];
if (PACKAGES === undefined) throw new Error("pnpm-workspace.yaml holds no list of packages that built.ts can read");
const SOURCES = [...Array.from(PACKAGES.matchAll(/"(.+)"/gu), ([, name = ""]) => name), "package.json", "node_modules/.modules.yaml"];
/** Longer than a build takes on a busy machine: a build older than this has died. */
const BUILD_MS = 300_000;

/** Names the source as it stands: each file's path, size and time of change. Tests are not in the bundle. */
function stamp(): string {
  const hash = createHash("sha256");
  const read = (at: string): void => {
    const file = statSync(at);
    if (file.isDirectory())
      for (const name of readdirSync(at).sort())
        name === "node_modules" || name === "testing" || /\.(?:test|harness)\.ts$/u.test(name) || read(join(at, name));
    else hash.update(`${at} ${file.size} ${file.mtimeMs}\n`);
  };
  for (const s of SOURCES) read(join(REPO, s));
  return hash.digest("hex").slice(0, 16);
}

function build(out: string): void {
  const making = `${out}.${process.pid}`;
  mkdirSync(making, { recursive: true });
  const code = `import { bundleAo } from ${JSON.stringify(join(REPO, "cli/build/bundle.ts"))}; await bundleAo(${JSON.stringify(making)});`;
  const r = spawnSync(process.execPath, ["--input-type=module", "-e", code], { cwd: REPO, encoding: "utf8" });
  if (r.status !== 0) throw new Error(`the build of ao for the tests failed:\n${r.stdout}${r.stderr}`);
  for (const old of readdirSync(KEPT))
    if (Date.now() - statSync(join(KEPT, old)).mtimeMs > 24 * 3600_000) rmSync(join(KEPT, old), { recursive: true, force: true });
  renameSync(making, out);
}

let made: string | null = null;

/** The built ao.mjs of this source; a second test file that asks while it is made waits for it. */
export function builtAo(): string {
  if (made !== null) return made;
  mkdirSync(KEPT, { recursive: true });
  const out = join(KEPT, stamp());
  const lock = `${out}.lock`;
  while (!existsSync(out)) {
    try {
      mkdirSync(lock);
    } catch {
      const since = statSync(lock, { throwIfNoEntry: false })?.mtimeMs;
      if (since !== undefined && Date.now() - since > BUILD_MS) rmSync(lock, { recursive: true, force: true });
      Atomics.wait(new Int32Array(new SharedArrayBuffer(4)), 0, 0, 200);
      continue;
    }
    try {
      if (!existsSync(out)) build(out);
    } finally {
      rmSync(lock, { recursive: true, force: true });
    }
  }
  return (made = join(out, "ao.mjs"));
}
