import { spawn } from "node:child_process";
import { globSync, mkdirSync, readFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { defineConfig } from "vitest/config";

// Node keeps each source file it has stripped and compiled here, for the next process and the next run.
process.env.NODE_COMPILE_CACHE ??= join(import.meta.dirname, "node_modules/.cache/ao-tests-compiled");

// All that the tests of a run leave lies in one folder, which a shell takes away once the run is over, however it ended.
const name = `ao-tests-${process.pid}`;
if (!tmpdir().endsWith(name)) {
  process.env.TMPDIR = join(tmpdir(), name);
  mkdirSync(tmpdir(), { recursive: true });
  const over = 'while kill -0 "$1" 2> /dev/null; do sleep 1; done; sleep 2; rm -rf "$2"';
  spawn("sh", ["-c", over, "sh", String(process.pid), tmpdir()], { cwd: "/", detached: true, stdio: "ignore" }).unref();
}

// Vite turns a JSON module into an object literal with a source map of every character, which costs a worker
// hundreds of megabytes for the engine's generated tables. Node.js reads JSON so too, with a default export only.
const jsonAsNode = {
  name: "json-as-node",
  enforce: "pre",
  load(id) {
    if (!id.endsWith(".json")) return null;
    const code = `import { readFileSync } from "node:fs";\nexport default JSON.parse(readFileSync(${JSON.stringify(id)}, "utf8"));\n`;
    return { code, moduleType: "js" };
  },
};

const include = ["{engine,kernel}/*/src/**/*.test.ts", "{host,calls,cli}/src/**/*.test.ts"];
const exclude = ["**/node_modules/**"];
/** The files that put another module in one's place, which the files that share a worker's modules would all see. */
const mocking = globSync(include, { cwd: import.meta.dirname, exclude }).filter((f) =>
  /\bvi\.(?:mock|doMock)\(/u.test(readFileSync(join(import.meta.dirname, f), "utf8")),
);

const test = {
  include,
  exclude,
  restoreMocks: true,
  unstubGlobals: true,
  unstubEnvs: true,
  // ao's own folder, where a close keeps what an undo puts back: not the one of the person who runs the tests.
  env: { AO_DATA: join(tmpdir(), "ao-test-data") },
  // A timeout catches a hang only: some document tests take seconds on a busy machine.
  testTimeout: 60_000,
  hookTimeout: 60_000,
};
// Node reads the source itself, as it does for `node cli/src/main.ts`, and the files a worker runs share the modules
// it has read: reading them for each file anew took two fifths of the whole run.
export const shared = {
  ...test,
  experimental: { viteModuleRunner: false },
  isolate: false,
  setupFiles: [join(import.meta.dirname, "cli/src/testing/anew.ts")],
};

export default defineConfig({
  test: {
    projects: [
      { test: { ...shared, name: "shared", exclude: [...exclude, ...mocking] } },
      { plugins: [jsonAsNode], test: { ...test, name: "mocking", include: mocking } },
    ],
  },
});
