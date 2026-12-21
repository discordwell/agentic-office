// ao new on a PDF from a workbook, drawn by the real soffice (SOFFICE or the one on the PATH): its visible sheets in
// tab order, a wide sheet one page wide with its last column on the page of its first and its heading row atop its
// next page, the hidden and the empty sheet named; the file's own scale as set; sheets named, in a page-order.md
// line too; a sheet the workbook lacks refused with nothing made.
import { existsSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, beforeAll, expect, it } from "vitest";
import { sofficeOf } from "@agentic-office/host/soffice";
import { runAo } from "./cli.ts";
import { besides, folderLines, pageMd, removeFolders, textPdf } from "./testing/page-files.ts";
import { soundingsBook } from "./testing/print-sources.ts";

let env: NodeJS.ProcessEnv = {};
beforeAll(() => {
  const real = sofficeOf(process.env);
  if (real === null) throw new Error("the harness needs LibreOffice: set SOFFICE to its soffice");
  env = { PATH: process.env["PATH"] ?? "", SOFFICE: real };
});
afterEach(removeFolders);

const pageLines = (file: string): string[] =>
  folderLines(file, "page-order.md").filter((l) => l.startsWith("{"));

it("draws every visible sheet, the wide one a page wide with its heading row atop its next page", async () => {
  const book = besides({ "book.xlsx": soundingsBook() })["book.xlsx"] ?? "";
  const before = readFileSync(book);
  const made = join(dirname(book), "made.pdf");
  const said = await runAo(["new", made, "--from", book], env);
  expect(said.exit).toBe(0);
  expect(said.text.split("\n")[0]).toBe(
    'made.pdf: 4 pages: the 3 sheets of "book.xlsx" in tab order: "Tally" 1 page, "Soundings" 2 pages and "Gaskets" 1 page. book.xlsx is as it was.',
  );
  expect(said.text).toMatch(/Scaled to one page wide, as its columns run past the page: "Soundings" to about \d+%/u);
  expect(said.text).toContain('Left out: the hidden sheet "Shim" of "book.xlsx"');
  expect(said.text).toContain('No page: "Grommets" holds nothing to print.');
  expect(said.text).toContain('"Gaskets" stores no value for 2 formulas (C2 and C3): LibreOffice worked them out');
  expect(said.text).toMatch(/Drawn by LibreOffice \d+\.\d+, not Excel/u);
  const lines = pageLines(made);
  expect(lines[1]).toContain('from "book.xlsx" sheet "Soundings" page 1');
  expect(pageMd(made, 2)).toContain("Gauge 1");
  expect(pageMd(made, 2)).toContain("Last column here");
  expect(pageMd(made, 3)).toContain("Week 1");
  expect(pageMd(made, 3)).toContain("end of row 100");
  expect([1, 2, 3, 4].map((p) => pageMd(made, p)).join("\n")).not.toContain("kept back");
  expect(readFileSync(book).equals(before)).toBe(true);
});

it("keeps the file's own scale as set, the last column on a page of its own", async () => {
  const book = besides({ "book.xlsx": soundingsBook() })["book.xlsx"] ?? "";
  const made = join(dirname(book), "as-set.pdf");
  const said = await runAo(["new", made, "--from", `${book} · as set`], env);
  expect(said.exit).toBe(0);
  expect(said.text).not.toContain("Scaled to one page wide");
  expect(pageMd(made, 2)).toContain("Gauge 1");
  expect(pageMd(made, 2)).not.toContain("Last column here");
});

it("brings the sheets a page-order.md line names, a hidden one too, in tab order", async () => {
  const minutes = textPdf([{ lines: ["Minutes of the spring meeting"] }]);
  const file = besides({ "minutes.pdf": minutes, "book.xlsx": soundingsBook() })["minutes.pdf"] ?? "";
  await runAo(["open", file], env);
  const at = join(`${file}.ao`, "page-order.md");
  const [one = ""] = pageLines(file);
  rmSync(at, { force: true });
  writeFileSync(at, `${one}\nall of "book.xlsx" · sheets "Gaskets", "Shim"\n`);
  const said = await runAo(["save", file], env);
  expect(said.exit).toBe(0);
  expect(said.text.split("\n")[0]).toBe("minutes.pdf: 3 pages.");
  const lines = pageLines(file);
  expect(lines[1]).toContain('from "book.xlsx" sheet "Shim"');
  expect(lines[2]).toContain('from "book.xlsx" sheet "Gaskets"');
  expect(pageMd(file, 2)).toContain("kept back");
});

it("refuses a sheet the workbook does not hold, with nothing made", async () => {
  const book = besides({ "book.xlsx": soundingsBook() })["book.xlsx"] ?? "";
  const made = join(dirname(book), "none.pdf");
  const said = await runAo(["new", made, "--from", `${book} · sheet "Bolts"`], env);
  expect(said.exit).toBe(2);
  expect(said.text).toBe(
    'ao: book.xlsx was not drawn as pages: it has no sheet "Bolts": its sheets are "Tally", "Soundings", "Shim", "Grommets", "Gaskets". Nothing was made.',
  );
  expect(existsSync(made)).toBe(false);
});
