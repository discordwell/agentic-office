// The pages of a plan that hold its bars and no value, drawn by the real soffice (SOFFICE or the one on the PATH): the
// workbook's lower pages, and every page of a range of bars alone.
import { afterEach, beforeAll, expect, it } from "vitest";
import { sofficeOf } from "@agentic-office/host/soffice";
import { runAo } from "./cli.ts";
import { removeCopies } from "./testing/files.ts";
import { plan } from "./testing/plan-book.ts";

let env: NodeJS.ProcessEnv = {};
beforeAll(() => {
  const real = sofficeOf(process.env);
  if (real === null) throw new Error("the harness needs LibreOffice: set SOFFICE to its soffice");
  env = { PATH: process.env["PATH"] ?? "", SOFFICE: real };
});
afterEach(removeCopies);

it.each(["rule", "fills"] as const)("draws every page of bars drawn by %s", async (by) => {
  const file = await plan(by);
  const whole = await runAo(["look", file], env);
  expect(whole.text).toMatch(/^6 pages in all/mu);
  const range = await runAo(["look", file, "--range", "D2:U60"], env);
  expect(range.text).toMatch(/^6 pages in all/mu);
}, 120_000);
