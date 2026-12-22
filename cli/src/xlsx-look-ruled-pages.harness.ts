// The pages of ruled rows with no value on them, drawn by the real soffice (SOFFICE or the one on the PATH): as many as
// the look's note leaves for it to draw.
import { afterEach, beforeAll, expect, it } from "vitest";
import { sofficeOf } from "@agentic-office/host/soffice";
import { runAo } from "./cli.ts";
import { removeCopies } from "./testing/files.ts";
import { ruled } from "./testing/ruled-book.ts";

let env: NodeJS.ProcessEnv = {};
beforeAll(() => {
  const real = sofficeOf(process.env);
  if (real === null) throw new Error("the harness needs LibreOffice: set SOFFICE to its soffice");
  env = { PATH: process.env["PATH"] ?? "", SOFFICE: real };
});
afterEach(removeCopies);

it.each([
  [85, null, "2 pages", false],
  [86, null, "1 page", true],
  [300, 300, "7 pages", false],
  [968, 968, "22 pages", false],
  [969, 969, "1 page", true],
] as const)("draws rows ruled to %i, the print area's end %s, on %s", async (last, area, pages, left) => {
  const look = await runAo(["look", await ruled(last, area), "--pages", "1-30"], env);
  expect(look.text).toMatch(new RegExp(`^${pages} in all`, "mu"));
  expect(look.text.includes("drawn here")).toBe(left);
}, 120_000);
