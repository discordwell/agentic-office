// Builds ao: `node cli/build/build.ts <out> [--target <platform>]...`. It bundles ao and its workers (bundle.ts),
// then makes one executable with Node's own single-executable build: for this machine over this Node, and for each
// --target over Node's official binary of this Node's version, fetched from the URL and checked against the SHA-256
// that the lockfile's entry for devEngines' runtime names. A target that is this machine's platform is built over
// that binary too. macOS runs its two only once they are signed. The bundle in <out> also runs on a plain `node
// <out>/ao.mjs`.
import { spawnSync } from "node:child_process";
import { createHash } from "node:crypto";
import { existsSync, mkdirSync, readFileSync, writeFileSync } from "node:fs";
import { basename, join, resolve } from "node:path";
import { parseArgs } from "node:util";
import { bundleAo, REPO } from "./bundle.ts";

/** Each platform ao is built for, and how the name of Node's archive for it ends on nodejs.org. */
const ARCHIVES: Readonly<Record<string, string>> = {
  "darwin-arm64": "darwin-arm64.tar.gz",
  "darwin-x64": "darwin-x64.tar.gz",
  "linux-x64": "linux-x64.tar.gz",
  "linux-arm64": "linux-arm64.tar.gz",
  "win32-x64": "win-x64.zip",
};

/**
 * One executable from the bundle in `out`, built by --build-sea over `node` (null: this Node). The executable keeps
 * `main` as it is written, so it is relative to `out`: then two builds of one tree in two folders are the same bytes.
 */
function executable(
  out: string,
  name: string,
  node: string | null,
  assets: Record<string, string>,
): void {
  const config = join(out, `sea-${name}.json`);
  writeFileSync(
    config,
    `${JSON.stringify(
      {
        main: "ao.mjs",
        mainFormat: "module",
        output: join(out, name),
        disableExperimentalSEAWarning: true,
        useCodeCache: false,
        useSnapshot: false,
        assets,
        ...(node === null ? {} : { executable: node }),
      },
      null,
      1,
    )}\n`,
  );
  const r = spawnSync(process.execPath, ["--build-sea", config], { cwd: out, encoding: "utf8" });
  process.stdout.write(`${name}: --build-sea exit ${r.status}\n${r.stdout}${r.stderr}`);
  if (r.status !== 0) throw new Error(`--build-sea for ${name} failed`);
}

const sha256 = (bytes: Uint8Array): string => createHash("sha256").update(bytes).digest("base64");

/** The URL and SHA-256 that the lockfile's entry for devEngines' runtime names for this Node's archive for `platform`. */
function pinned(platform: string): { readonly url: string; readonly integrity: string } {
  const ending = ARCHIVES[platform];
  if (ending === undefined)
    throw new Error(
      `no build for ${platform}: the platforms are ${Object.keys(ARCHIVES).join(", ")}`,
    );
  const lock = readFileSync(join(REPO, "pnpm-lock.yaml"), "utf8");
  const name = `node-${process.version}-${ending}`.replaceAll(".", String.raw`\.`);
  const entry = String.raw`integrity: sha256-(\S+)\s+(?:prefix: \S+\s+)?type: binary\s+url: (\S+/${name})\s`;
  const [, integrity, url] = new RegExp(entry, "u").exec(lock) ?? [];
  if (integrity === undefined || url === undefined)
    throw new Error(
      `pnpm-lock.yaml names no Node ${process.version} for ${platform} in devEngines' runtime`,
    );
  return { url, integrity };
}

/** Node's official binary for `platform`, taken from its archive, which is kept in `out` so a second build reads it. */
async function officialNode(out: string, platform: string): Promise<string> {
  const { url, integrity } = pinned(platform);
  const archive = join(out, basename(url));
  if (!existsSync(archive) || sha256(readFileSync(archive)) !== integrity) {
    const response = await fetch(url);
    if (!response.ok) throw new Error(`${url}: HTTP ${response.status}`);
    const bytes = new Uint8Array(await response.arrayBuffer());
    if (sha256(bytes) !== integrity)
      throw new Error(`${url} has SHA-256 ${sha256(bytes)}, not the lockfile's ${integrity}`);
    writeFileSync(archive, bytes);
  }
  const zip = archive.endsWith(".zip");
  const inner = zip ? `${basename(url, ".zip")}/node.exe` : `${basename(url, ".tar.gz")}/bin/node`;
  const r = zip
    ? spawnSync("unzip", ["-o", "-q", archive, inner, "-d", out], { encoding: "utf8" })
    : spawnSync("tar", ["-xzf", archive, "-C", out, inner], { encoding: "utf8" });
  if (r.status !== 0) throw new Error(`no ${inner} could be taken from ${archive}: ${r.stderr}`);
  return join(out, inner);
}

const { positionals, values } = parseArgs({
  allowPositionals: true,
  options: { target: { type: "string", multiple: true } },
});
const [where] = positionals;
if (where === undefined) throw new Error("usage: build.ts <out> [--target <platform>]...");
const targets = values.target ?? [];
for (const t of targets) pinned(t);
const out = resolve(where);
mkdirSync(out, { recursive: true });
const assets = await bundleAo(out);
const own = `${process.platform}-${process.arch}`;
if (!targets.includes(own)) executable(out, `ao-${own}`, null, assets);
for (const t of targets)
  executable(
    out,
    `ao-${t}${t.startsWith("win32") ? ".exe" : ""}`,
    await officialNode(out, t),
    assets,
  );
