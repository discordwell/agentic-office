// Builds the library package: `node scripts/library.ts <out>` writes <out>/agentic-office-<version>.tgz. It holds the
// JavaScript and the declarations of every workspace package's src (tests left out), each package's other files as
// they are, and the plugin folder. A workspace package is a subpath: `@agentic-office/service/ao` is
// `agentic-office/service/ao`, and `agentic-office/service/src/<path>` is any file under the package's folder by its
// path. Imports between workspace packages become relative paths, so the package needs no other @agentic-office one.
import { spawnSync } from "node:child_process";
import { createHash } from "node:crypto";
import {
  copyFileSync,
  existsSync,
  mkdirSync,
  mkdtempSync,
  readdirSync,
  readFileSync,
  rmSync,
  statSync,
  writeFileSync,
} from "node:fs";
import { isBuiltin } from "node:module";
import { tmpdir } from "node:os";
import { dirname, join, relative, resolve, sep } from "node:path";

const REPO = resolve(import.meta.dirname, "..");
const SCOPE = "@agentic-office/";
const NAME = "agentic-office";

interface Workspace {
  readonly name: string;
  readonly folder: string;
  readonly exports: Readonly<Record<string, string>>;
  readonly dependencies: Readonly<Record<string, string>>;
  readonly devDependencies: Readonly<Record<string, string>>;
}

const json = (path: string): Record<string, unknown> =>
  JSON.parse(readFileSync(path, "utf8")) as Record<string, unknown>;
const strings = (v: unknown): Readonly<Record<string, string>> =>
  (v ?? {}) as Readonly<Record<string, string>>;
const posix = (p: string): string => p.split(sep).join("/");

/** The `packages` globs and the `catalog` of pnpm-workspace.yaml, which hold one entry a line. */
function workspaceFile(): { readonly globs: string[]; readonly catalog: Map<string, string> } {
  const globs: string[] = [];
  const catalog = new Map<string, string>();
  let block = "";
  for (const line of readFileSync(join(REPO, "pnpm-workspace.yaml"), "utf8").split("\n")) {
    const top = /^(\w+):/u.exec(line);
    if (top !== null) block = top[1] ?? "";
    const glob = /^\s+-\s+"?([^"]+)"?\s*$/u.exec(line);
    if (block === "packages" && glob?.[1] !== undefined) globs.push(glob[1]);
    const pin = /^\s+"?([^":\s]+)"?:\s*(\S+)\s*$/u.exec(line);
    if (block === "catalog" && pin?.[1] !== undefined && pin[2] !== undefined)
      catalog.set(pin[1], pin[2]);
  }
  return { globs, catalog };
}

function workspaces(globs: readonly string[]): Workspace[] {
  return globs.map((folder) => {
    if (folder.includes("*")) throw new Error(`library.ts reads no package glob: ${folder}`);
    const m = json(join(REPO, folder, "package.json"));
    return {
      name: String(m["name"]),
      folder,
      exports: strings(m["exports"]),
      dependencies: strings(m["dependencies"]),
      devDependencies: strings(m["devDependencies"]),
    };
  });
}

/** Every file under `dir`, relative to it, but node_modules. */
function walk(dir: string, under = ""): string[] {
  const out: string[] = [];
  for (const e of readdirSync(join(dir, under), { withFileTypes: true })) {
    const rel = under === "" ? e.name : `${under}/${e.name}`;
    if (e.name === "node_modules") continue;
    if (e.isDirectory()) out.push(...walk(dir, rel));
    else if (e.isFile()) out.push(rel);
  }
  return out;
}

/** The file a package's export names for `sub` ("." or "./x"), as a path in the package's folder, or null. */
function exportTarget(ws: Workspace, sub: string): string | null {
  const exact = ws.exports[sub];
  if (exact !== undefined) return exact;
  for (const [key, target] of Object.entries(ws.exports)) {
    const [pre, post] = key.split("*");
    if (post === undefined || pre === undefined) continue;
    if (sub.startsWith(pre) && sub.endsWith(post) && sub.length >= pre.length + post.length)
      return target.replace("*", sub.slice(pre.length, sub.length - post.length));
  }
  return null;
}

const emitted = (path: string, dts: boolean): string =>
  path.replace(/\.ts$/u, dts ? ".d.ts" : ".js");

/**
 * Import and export specifiers, `import(...)` and `import "..."` included. Text in a string or a comment can look like
 * one: a scoped specifier that is not a workspace export fails the build, and a bare one the catalog does not name is
 * not a package.
 */
const SPECIFIER = /(\bfrom\s*|\bimport\s*\(\s*|\bimport\s+)(["'])([^"'\s$`{}]+)\2/gu;
/** A worker or a file the code starts from a URL beside it, as the source names it. */
const TS_URL = /new URL\((["'])(\.{1,2}\/[^"']+)\.ts\1, import\.meta\.url\)/gu;

/** Rewrites one emitted file's specifiers; returns the third-party packages it imports. */
function rewrite(stage: string, file: string, byName: ReadonlyMap<string, Workspace>): string[] {
  const dts = file.endsWith(".d.ts");
  const third: string[] = [];
  const text = readFileSync(file, "utf8").replace(
    SPECIFIER,
    (whole: string, lead: string, q: string, spec: string) => {
      if (spec.startsWith(SCOPE)) {
        const [scope, name, ...rest] = spec.split("/");
        const ws = byName.get(`${scope}/${name}`);
        const target =
          ws === undefined ? null : exportTarget(ws, rest.length === 0 ? "." : `./${rest.join("/")}`);
        if (ws === undefined || target === null)
          throw new Error(`${relative(stage, file)}: no workspace export for ${spec}`);
        const to = join(stage, ws.folder, emitted(target, dts));
        if (!existsSync(to)) throw new Error(`${relative(stage, file)}: ${spec} is not built`);
        const rel = posix(relative(dirname(file), to.replace(/\.d\.ts$/u, ".js")));
        return `${lead}${q}${rel.startsWith(".") ? rel : `./${rel}`}${q}`;
      }
      if (spec.startsWith(".")) {
        if (/\.tsx?$/u.test(spec)) return `${lead}${q}${spec.replace(/\.tsx?$/u, ".js")}${q}`;
        return whole;
      }
      if (!isBuiltin(spec)) {
        const parts = spec.split("/");
        third.push(spec.startsWith("@") ? `${parts[0]}/${parts[1]}` : (parts[0] ?? spec));
      }
      return whole;
    },
  );
  const out = dts ? text : text.replace(TS_URL, "new URL($1$2.js$1, import.meta.url)");
  if (/new URL\(["'][^"']+\.ts["']/u.test(out))
    throw new Error(`${relative(stage, file)} starts a .ts file by URL, which the package does not hold`);
  writeFileSync(file, out);
  return third;
}

/** The package's exports: each workspace package's own under its name, and its folders' files by path. */
function exportsOf(all: readonly Workspace[], stage: string): Record<string, unknown> {
  const map: Record<string, unknown> = { "./package.json": "./package.json" };
  for (const ws of all) {
    const prefix = `./${ws.name.slice(SCOPE.length)}`;
    for (const [key, target] of Object.entries(ws.exports)) {
      const at = `./${posix(join(ws.folder, target))}`;
      map[key === "." ? prefix : `${prefix}${key.slice(1)}`] = {
        types: emitted(at, true),
        default: emitted(at, false),
      };
    }
    for (const e of readdirSync(join(stage, ws.folder), { withFileTypes: true }))
      if (e.isDirectory()) map[`${prefix}/${e.name}/*`] = `./${ws.folder}/${e.name}/*`;
  }
  map["./plugin/*"] = "./plugin/*";
  return map;
}

function tsc(config: string): void {
  const r = spawnSync(join(REPO, "node_modules/.bin/tsc"), ["-p", config], {
    cwd: REPO,
    encoding: "utf8",
  });
  process.stdout.write(`${r.stdout}${r.stderr}`);
  if (r.status !== 0) throw new Error(`tsc exited ${r.status}`);
}

const [where] = process.argv.slice(2);
if (where === undefined) throw new Error("usage: library.ts <out>");
const out = resolve(where);
mkdirSync(out, { recursive: true });
const { globs, catalog } = workspaceFile();
const all = workspaces(globs);
const byName = new Map(all.map((w) => [w.name, w] as const));
const version = String(json(join(REPO, "package.json"))["version"]);
// Outside the repository, so pnpm packs it as a package of its own and not as a member of this workspace.
const work = mkdtempSync(join(tmpdir(), "agentic-office-library-"));
const stage = join(work, "package");
try {
  const config = join(work, "tsconfig.json");
  writeFileSync(
    config,
    JSON.stringify({
      extends: join(REPO, "tsconfig.json"),
      compilerOptions: {
        noEmit: false,
        declaration: true,
        rootDir: REPO,
        outDir: stage,
        // A config's own folder is where its type roots are looked for, and this one is outside the repository.
        typeRoots: [join(REPO, "node_modules/@types")],
      },
      include: all.map((w) => join(REPO, w.folder, "src")),
      exclude: [join(REPO, "**/*.test.ts"), join(REPO, "**/node_modules/**")],
    }),
  );
  tsc(config);
  const third = new Set<string>();
  for (const f of walk(stage))
    if (f.endsWith(".js") || f.endsWith(".d.ts"))
      for (const t of rewrite(stage, join(stage, f), byName)) third.add(t);
  // Every other file of a package (its data, a test's input, its fixtures) and the plugin, as they are.
  const others: string[] = [];
  for (const w of all)
    for (const f of walk(join(REPO, w.folder)))
      if (f !== "package.json" && !f.endsWith(".ts")) others.push(`${w.folder}/${f}`);
  for (const f of walk(join(REPO, "plugin"))) others.push(`plugin/${f}`);
  for (const f of [...others, "LICENSE", "NOTICE", "README.md"]) {
    mkdirSync(dirname(join(stage, f)), { recursive: true });
    copyFileSync(join(REPO, f), join(stage, f));
  }
  // A dependency of a workspace package is the library's; one that only a test helper or the bench imports (a
  // workspace package's dev dependency) is an optional peer, and @types of it come with it.
  const runtime = new Set(all.flatMap((w) => Object.keys(w.dependencies)));
  const dependencies: Record<string, string> = {};
  const peers: Record<string, string> = {};
  for (const t of [...third].sort()) {
    const v = catalog.get(t);
    if (v === undefined) continue;
    if (runtime.has(t)) dependencies[t] = v;
    else if (all.some((w) => t in w.devDependencies)) {
      peers[t] = v;
      const types = catalog.get(`@types/${t}`);
      if (types !== undefined) peers[`@types/${t}`] = types;
    } else throw new Error(`the package imports ${t}, which no workspace package depends on`);
  }
  const manifest = {
    name: NAME,
    version,
    description:
      "The agentic office's engine for Word files, workbooks, decks and PDFs, " +
      "its host on disk and its command line, as a library.",
    license: "Apache-2.0",
    repository: { type: "git", url: "https://github.com/discordwell/agentic-office" },
    type: "module",
    exports: exportsOf(all, stage),
    dependencies,
    peerDependencies: peers,
    peerDependenciesMeta: Object.fromEntries(
      Object.keys(peers).map((p) => [p, { optional: true }]),
    ),
  };
  writeFileSync(join(stage, "package.json"), `${JSON.stringify(manifest, null, 2)}\n`);
  for (const [key, target] of Object.entries(manifest.exports)) {
    const files = typeof target === "string" ? [] : Object.values(target as Record<string, string>);
    for (const t of files)
      if (!t.includes("*") && !existsSync(join(stage, t)))
        throw new Error(`export ${key} names ${t}, which is not built`);
  }
  // Started in the repository, so the pnpm that packageManager names packs it.
  const pack = spawnSync("pnpm", ["--dir", stage, "pack", "--pack-destination", out], {
    cwd: REPO,
    encoding: "utf8",
  });
  const tarball = join(out, `${NAME}-${version}.tgz`);
  if (pack.status !== 0 || !existsSync(tarball)) {
    process.stdout.write(`${pack.stdout}${pack.stderr}`);
    throw new Error(`pnpm pack exited ${pack.status}`);
  }
  const hash = createHash("sha256").update(readFileSync(tarball)).digest("hex");
  const count = walk(stage).length;
  process.stdout.write(
    `library: ${tarball}, ${count} files, ${statSync(tarball).size} bytes, SHA-256 ${hash}\n`,
  );
} finally {
  rmSync(work, { recursive: true, force: true });
}
