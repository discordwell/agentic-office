import { defineConfig } from "vitest/config";
import { shared } from "./vitest.config.mjs";

// The tests of every change, `*.always.test.ts`: each kind of file is opened, changed and saved with nothing lost, the
// calls keep their shape, and what once harmed a person's file does not come back. `pnpm test` runs them too.
export default defineConfig({
  test: { ...shared, include: ["{engine,kernel}/*/src/**/*.always.test.ts", "{host,calls,cli}/src/**/*.always.test.ts"] },
});
