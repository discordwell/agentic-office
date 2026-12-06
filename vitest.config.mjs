import { defineConfig } from "vitest/config";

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

export default defineConfig({
  plugins: [jsonAsNode],
  test: {
    include: ["{engine,kernel}/*/src/**/*.test.ts", "{host,cli}/src/**/*.test.ts"],
    exclude: ["**/node_modules/**"],
    restoreMocks: true,
    unstubGlobals: true,
    unstubEnvs: true,
    // A timeout catches a hang only: some document tests take seconds on a busy machine.
    testTimeout: 60_000,
    hookTimeout: 60_000,
  },
});
