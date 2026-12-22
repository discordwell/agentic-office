// Workbooks whose file names no style, drawn by the real soffice (SOFFICE or the one on the PATH): each page is drawn
// as that of the workbook that names its Normal style, in the file's font at its size, and is not called scaled.
import { dirname, join } from "node:path";
import { afterEach, beforeAll, expect, it } from "vitest";
import { sofficeOf } from "@agentic-office/host/soffice";
import { runAo } from "./cli.ts";
import { besides, removeFolders } from "./testing/page-files.ts";
import { sheetsOf } from "./testing/pdf-sheets.ts";
import { baselessBook, namedBook, stylelessBook, unnamedBook } from "./testing/unnamed-book.ts";

let env: NodeJS.ProcessEnv = {};
beforeAll(() => {
  const real = sofficeOf(process.env);
  if (real === null) throw new Error("the harness needs LibreOffice: set SOFFICE to its soffice");
  env = { PATH: process.env["PATH"] ?? "", SOFFICE: real };
});
afterEach(removeFolders);

async function drawn(book: Uint8Array): Promise<{ receipt: string; pages: string[] }> {
  const path = besides({ "dowels.xlsx": book })["dowels.xlsx"] ?? "";
  const pdf = join(dirname(path), "dowels.pdf");
  const said = await runAo(["new", pdf, "--from", path], env);
  expect(said.exit).toBe(0);
  return { receipt: said.text.split("\n\n")[0] ?? "", pages: (await sheetsOf(pdf)).map((s) => s.ops) };
}

it("draws a workbook that names no style as the one that names it", async () => {
  const named = await drawn(namedBook());
  expect(named.receipt).not.toContain("Scaled");
  expect(await drawn(unnamedBook())).toEqual(named);
  expect(await drawn(baselessBook())).toEqual(named);
  expect(await drawn(stylelessBook())).toEqual(named);
}, 240_000);
