// The values a workbook stores drawn by the real soffice (SOFFICE or the one on the PATH): an array's, a spill's and
// those of functions LibreOffice lacks stand on the page, never as #NAME?; a formula with no stored value that it
// cannot work out is named.
import { dirname, join } from "node:path";
import { afterEach, beforeAll, expect, it } from "vitest";
import { sofficeOf } from "@agentic-office/host/soffice";
import { runAo } from "./cli.ts";
import { dowelBook } from "./testing/dowel-book.ts";
import { besides, pageMd, removeFolders } from "./testing/page-files.ts";

let env: NodeJS.ProcessEnv = {};
beforeAll(() => {
  const real = sofficeOf(process.env);
  if (real === null) throw new Error("the harness needs LibreOffice: set SOFFICE to its soffice");
  env = { PATH: process.env["PATH"] ?? "", SOFFICE: real };
});
afterEach(removeFolders);

it("draws the stored values of spills and lacking functions, and names the two cells it could not work out", async () => {
  const path = besides({ "dowels.xlsx": dowelBook() })["dowels.xlsx"] ?? "";
  const made = join(dirname(path), "dowels.pdf");
  const said = await runAo(["new", made, "--from", path], env);
  expect(said.exit).toBe(0);
  const page = pageMd(made, 1);
  for (const v of ["41", "82", "123", "164", "spindlecotter", "#N/A", "440"]) expect(page).toContain(v);
  // The two parts over 100 with their counts stand beside the list they come from.
  expect(page.match(/washer/gu)?.length).toBe(2);
  expect(page.match(/\b200\b/gu)?.length).toBe(2);
  expect(page.match(/#NAME\?/gu)?.length).toBe(2);
  expect(said.text).toContain('#NAME? in B9 and B10 of "Dowels"');
}, 60_000);
