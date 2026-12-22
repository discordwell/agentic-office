// ao as plain JavaScript: one bundle for the program's start, one for its work and one for each worker it starts, each
// whole in itself, with PDFium's and IronCalc's WebAssembly beside them. The workers start from `.ts` URLs in the source, so each such URL is
// rewritten to aoAsset (assets.ts), which finds the built file beside the bundle or in the executable. A worker or file
// URL the table below does not name fails the build, so none is left pointing at a source file.
import { createHash } from "node:crypto";
import {
  copyFileSync,
  readdirSync,
  readFileSync,
  realpathSync,
  rmSync,
  writeFileSync,
} from "node:fs";
import { join, relative, resolve } from "node:path";
import { build, type Plugin } from "vite";
import { BUILD_ID } from "./assets.ts";

export const REPO: string = resolve(import.meta.dirname, "../..");
const ASSETS = join(import.meta.dirname, "assets.ts");
const RUNTIME = "engine/runtime";

/** Each bundle, by the name it is built to, and the source it starts from (PDF.js's worker: pdfjsEntry). */
export const ENTRIES: Readonly<Record<string, string>> = {
  ao: "cli/src/main.ts",
  "ao-work": "cli/src/work.ts",
  "pdfium-worker": `${RUNTIME}/src/pdf/pdfium-worker.ts`,
  "regex-probe": "kernel/tools/src/regex/probe.ts",
  "ironcalc-engine": `${RUNTIME}/src/calc/engine.ts`,
};

interface Rewrite {
  readonly file: string;
  readonly from: string;
  readonly to: string;
}
const REWRITES: readonly Rewrite[] = [
  { file: "cli/src/main.ts", from: 'import("./work.ts")', to: 'aoModule("ao-work.mjs")' },
  {
    file: "engine/runtime/src/pdf/pdfium.ts",
    from: 'new URL("./pdfium-worker.ts", import.meta.url)',
    to: 'aoAsset("pdfium-worker.mjs")',
  },
  {
    file: "engine/runtime/src/pdf/pdfium.ts",
    from: 'new URL("pdfium.wasm", import.meta.resolve("@embedpdf/pdfium"))',
    to: 'aoAsset("pdfium.wasm")',
  },
  {
    file: "engine/runtime/src/pdf/pdfjs.ts",
    from: 'new URL("./pdfjs-worker.ts", import.meta.url)',
    to: 'aoAsset("pdfjs-worker.mjs")',
  },
  {
    file: "engine/runtime/src/calc/ironcalc.ts",
    from: 'new URL("wasm_bg.wasm", import.meta.resolve("@ironcalc/wasm-xlsx"))',
    to: 'aoAsset("ironcalc.wasm")',
  },
  {
    file: "engine/runtime/src/calc/ironcalc.ts",
    from: 'new URL("./engine.ts", import.meta.url)',
    to: 'aoAsset("ironcalc-engine.mjs")',
  },
  {
    file: "kernel/tools/src/regex/index.ts",
    from: 'new URL("./probe.ts", import.meta.url)',
    to: 'aoAsset("regex-probe.mjs")',
  },
];
const FILE_URL = /new URL\([^)]*import\.meta\.url\)|import\.meta\.resolve\(/u;

function carryAssets(): Plugin {
  return {
    name: "ao-carry-assets",
    transform(code, id) {
      const path = id.split("?")[0] ?? id;
      const rel = relative(REPO, path);
      if (rel.startsWith("..") || rel.includes("node_modules/") || path === ASSETS) return null;
      const mine = REWRITES.filter((r) => r.file === rel);
      let out = code;
      for (const r of mine) {
        if (!out.includes(r.from)) this.error(`${rel} no longer holds ${r.from}: change bundle.ts`);
        out = out.replace(r.from, r.to);
      }
      if (FILE_URL.test(out)) this.error(`${rel} builds a file URL the bundle does not carry`);
      return mine.length === 0
        ? null
        : `import { aoAsset, aoModule } from ${JSON.stringify(ASSETS)};\n${out}`;
    },
  };
}

async function bundle(name: string, entry: string, out: string): Promise<void> {
  await build({
    configFile: false,
    envDir: false,
    root: REPO,
    publicDir: false,
    logLevel: "warn",
    plugins: [carryAssets()],
    ssr: { noExternal: true },
    build: {
      ssr: true,
      target: "esnext",
      outDir: out,
      emptyOutDir: false,
      minify: false,
      copyPublicDir: false,
      reportCompressedSize: false,
      rolldownOptions: {
        input: { [name]: resolve(REPO, entry) },
        output: { format: "es", entryFileNames: `${name}.mjs`, codeSplitting: false },
      },
    },
  });
}

/** The runtime's copy of a package. */
const runtimePackage = (name: string): string =>
  realpathSync(join(REPO, `${RUNTIME}/node_modules/${name}`));

/** The one file of a package the runtime imports whose path ends so: a WebAssembly file. */
function packageFile(name: string, ending: string): string {
  const pkg = runtimePackage(name);
  const hits = readdirSync(pkg, { recursive: true, encoding: "utf8" }).filter((p) =>
    p.endsWith(ending),
  );
  const [one, ...more] = hits;
  if (one === undefined || more.length > 0)
    throw new Error(`${name} holds ${hits.length} ${ending} files: ${hits.join(", ")}`);
  return join(pkg, one);
}

/**
 * PDF.js's worker, bundled whole: in Node, PDF.js runs its own worker in the same thread, and it takes that worker
 * from globalThis.pdfjsWorker when set, so it never imports pdf.worker.mjs by a path the bundle does not carry.
 * Loaded with no @napi-rs/canvas, PDF.js warns on standard error that it cannot draw; ao reads with it and never
 * draws, and an agent reads the warning as a broken renderer, so those two warnings are dropped.
 */
const CANVAS_WARNING = String.raw`/^Warning: Cannot (load "@napi-rs\/canvas"|polyfill \x60(DOMMatrix|Path2D)\x60)/u`;

async function pdfjsEntry(out: string): Promise<void> {
  const entry = join(out, "pdfjs-entry.mjs");
  const worker = join(runtimePackage("pdfjs-dist"), "legacy/build/pdf.worker.mjs");
  writeFileSync(
    entry,
    [
      `import * as pdfjsWorker from ${JSON.stringify(worker)};`,
      "globalThis.pdfjsWorker = pdfjsWorker;",
      "const warn = console.warn;",
      `console.warn = (...a) => { if (!${CANVAS_WARNING}.test(String(a[0]))) warn(...a); };`,
      `await import(${JSON.stringify(join(REPO, RUNTIME, "src/pdf/pdfjs-worker.ts"))});`,
    ].join("\n"),
  );
  try {
    await bundle("pdfjs-worker", entry, out);
  } finally {
    rmSync(entry, { force: true });
  }
}

/** The bundles and the WebAssembly in `out`, and the build's id written beside them; the asset files, by name. */
export async function bundleAo(out: string): Promise<Record<string, string>> {
  for (const [name, entry] of Object.entries(ENTRIES)) await bundle(name, entry, out);
  await pdfjsEntry(out);
  copyFileSync(packageFile("@embedpdf/pdfium", "pdfium.wasm"), join(out, "pdfium.wasm"));
  copyFileSync(packageFile("@ironcalc/wasm-xlsx", "wasm_bg.wasm"), join(out, "ironcalc.wasm"));
  const workers = ["ao-work", "pdfium-worker", "regex-probe", "ironcalc-engine", "pdfjs-worker"];
  const assets = [...workers.map((w) => `${w}.mjs`), "pdfium.wasm", "ironcalc.wasm"];
  const hash = createHash("sha256");
  for (const name of ["ao.mjs", ...assets]) hash.update(readFileSync(join(out, name)));
  writeFileSync(join(out, BUILD_ID), hash.digest("hex").slice(0, 16));
  return Object.fromEntries([...assets, BUILD_ID].map((n) => [n, join(out, n)]));
}
