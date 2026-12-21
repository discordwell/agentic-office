// A page brought in on two lines of page-order.md, as a divider sheet between chapters is, or in two spans that
// overlap, comes in each time, each copy with its own field and its links to the pages that came with it.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { besides, folderLines, pageMd, removeFolders, textPdf } from "./testing/page-files.ts";

afterEach(removeFolders);

const chantry = textPdf(["one", "two"].map((n) => ({ lines: [`Chantry chapter ${n}`] })));
/** A divider with a field (object 10) and a link to page 2 (object 11), and two pages after it. */
const teazle = textPdf(
  [{ lines: ["Teazle divider"], keys: " /Annots [10 0 R 11 0 R]" }, { lines: ["Teazle list"] }, { lines: ["Teazle map"] }],
  " /AcroForm << /Fields [10 0 R] /DA (/Helv 0 Tf 0 g) >>",
  [
    "<< /Type /Annot /Subtype /Widget /FT /Tx /T (Initialled) /V (O. Wherry) /Rect [72 600 300 620] /P 3 0 R /F 4 >>",
    "<< /Type /Annot /Subtype /Link /Rect [72 500 300 520] /Border [0 0 0] /Dest [4 0 R /Fit] >>",
  ],
);

async function saved(edit: (lines: string[]) => string[]): Promise<{ file: string; exit: number; text: string }> {
  const file = besides({ "chantry.pdf": chantry, "teazle.pdf": teazle })["chantry.pdf"] ?? "";
  await runAo(["open", file], {});
  const order = join(`${file}.ao`, "page-order.md");
  writeFileSync(order, `${edit(folderLines(file, "page-order.md").filter((l) => l.startsWith("{"))).join("\n")}\n`);
  return { file, ...(await runAo(["save", file], {})) };
}

it("brings a page in on each line that asks for it, each copy with a field of its own", async () => {
  const said = await saved(([one = "", two = ""]) => [
    'page 1 of "teazle.pdf"',
    one,
    'page 1 of "teazle.pdf"',
    two,
    'page 2 of "teazle.pdf"',
  ]);
  expect([said.exit, said.text.split("\n")[0]]).toEqual([0, "chantry.pdf: 5 pages."]);
  expect([1, 2, 3, 4, 5].map((n) => /(?:Teazle|Chantry)[\w ]*/u.exec(pageMd(said.file, n))?.[0])).toEqual([
    "Teazle divider",
    "Chantry chapter one",
    "Teazle divider",
    "Chantry chapter two",
    "Teazle list",
  ]);
  const fields = folderLines(said.file, "fields.md").filter((l) => l.startsWith("{"));
  expect(fields.map((l) => /\} (.*?) .*: (.*)$/u.exec(l)?.slice(1))).toEqual([["Initialled", "O. Wherry"], ["Initialled", "O. Wherry"]]);
  expect(said.text).toContain('the field "Initialled" of "teazle.pdf" is now "Initialled 2", as another field in chantry.pdf has its name');
  // Both dividers' links go to the one copy of page 2.
  const links = [...readFileSync(said.file).toString("latin1").matchAll(/\/Subtype\s*\/Link[^>]*?\/Dest\s*\[\s*(\d+) 0 R/gu)].map((m) => m[1]);
  expect([links.length, new Set(links).size]).toEqual([2, 1]);
  expect(said.text).not.toContain("Not carried");
});

it("brings in every page of two spans that overlap", async () => {
  const said = await saved((own) => [...own, 'pages 1-2 of "teazle.pdf"', 'pages 2-3 of "teazle.pdf"']);
  expect([said.exit, said.text.split("\n")[0]]).toEqual([0, "chantry.pdf: 6 pages."]);
  expect(said.text).toContain('pages 3-4 are pages 1-2 of "teazle.pdf" and pages 5-6 are pages 2-3 of "teazle.pdf"');
});

it("takes the file's own page line once, by its line, and says which line brings a second copy of the page", async () => {
  const twice = await saved(([one = "", two = ""]) => [one, two, one]);
  expect(twice.exit).toBe(1);
  expect(twice.text).toContain("page-order.md line 3 page 1: line 1 lists page 1 too: a page's own line goes in once");
  expect(twice.text).toContain("a second copy of it is a line `page 1 of` with this file's name in quotes");
  const copied = await saved((own) => [...own, 'page 1 of "chantry.pdf"']);
  expect([copied.exit, copied.text.split("\n")[0]]).toEqual([0, "chantry.pdf: 3 pages."]);
  expect(pageMd(copied.file, 3)).toContain("Chantry chapter one");
});
