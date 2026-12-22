import { defineConfig } from "vitest/config";
import { shared } from "./vitest.config.mjs";

// The harness: tests that run LibreOffice's soffice, SOFFICE or the one on the PATH, which the repository does not
// ship. `pnpm run harness` runs them where it is installed; `pnpm test` never does.
export default defineConfig({
  test: { ...shared, include: ["{engine,kernel}/*/src/**/*.harness.ts", "{host,cli}/src/**/*.harness.ts"] },
});
