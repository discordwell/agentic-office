// A workbook's look drawn by the real soffice (SOFFICE or the one on the PATH): a spill's stored values stand on the
// page, where it showed #NAME?.
import { afterEach, beforeAll, expect, it } from "vitest";
import { sofficeOf } from "@agentic-office/host/soffice";
import { runAo } from "./cli.ts";
import { dowelBook } from "./testing/dowel-book.ts";
import { removeCopies, written } from "./testing/files.ts";

let env: NodeJS.ProcessEnv = {};
beforeAll(() => {
  const real = sofficeOf(process.env);
  if (real === null) throw new Error("the harness needs LibreOffice: set SOFFICE to its soffice");
  env = { PATH: process.env["PATH"] ?? "", SOFFICE: real };
});
afterEach(removeCopies);

it("draws a spill's stored values", async () => {
  const said = await runAo(["look", written("Dowels.xlsx", dowelBook())], env);
  expect(said.exit, said.text).toBe(0);
  expect(said.text).toContain("page 1: part count over 100 how many spindle 120 spindle 120 cotter 80");
  expect(said.text).toContain("page 2: 41 82 123 164");
}, 60_000);
