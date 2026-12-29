import { defineConfig } from "vitest/config";
import { shared } from "./vitest.config.mjs";

const all = (end) => [`{engine,kernel}/*/src/**/*.${end}`, `{host,calls,cli}/src/**/*.${end}`];

// The harness, which `pnpm test` never runs: tests that run LibreOffice's soffice, SOFFICE or the one on the PATH, which
// the repository does not ship, and then the tests of time, `*.time.harness.ts`, one after the other with nothing beside.
export default defineConfig({
  test: {
    projects: [
      { test: { ...shared, name: "drawn", include: all("harness.ts"), exclude: [...shared.exclude, "**/*.time.harness.ts"], sequence: { groupOrder: 0 } } },
      { test: { ...shared, name: "time", include: all("time.harness.ts"), maxWorkers: 1, sequence: { groupOrder: 1 } } },
    ],
  },
});
