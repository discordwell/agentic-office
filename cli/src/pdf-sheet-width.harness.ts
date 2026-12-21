// Sheets that fill their page's width drawn by the real soffice (SOFFICE or the one on the PATH): one page each, the
// last column on it, in a default font LibreOffice sets wider, and with a picture beside the table.
import { dirname, join } from "node:path";
import { afterEach, beforeAll, expect, it } from "vitest";
import { writeXlsx, XSheet } from "@agentic-office/bench/generator/xlsx";
import { sofficeOf } from "@agentic-office/host/soffice";
import { runAo } from "./cli.ts";
import { withPart } from "./testing/book-part.ts";
import { besides, pageMd, removeFolders } from "./testing/page-files.ts";
import { framedSquarePng } from "./testing/png.ts";

let env: NodeJS.ProcessEnv = {};
beforeAll(() => {
  const real = sofficeOf(process.env);
  if (real === null) throw new Error("the harness needs LibreOffice: set SOFFICE to its soffice");
  env = { PATH: process.env["PATH"] ?? "", SOFFICE: real };
});
afterEach(removeFolders);

async function drawn(book: Uint8Array): Promise<{ first: string; made: string }> {
  const path = besides({ "dowels.xlsx": book })["dowels.xlsx"] ?? "";
  const made = join(dirname(path), "dowels.pdf");
  const said = await runAo(["new", made, "--from", path], env);
  expect(said.exit).toBe(0);
  return { first: said.text.split("\n")[0] ?? "", made };
}

function weeks(count: number): XSheet {
  const s = new XSheet("Dowels");
  s.line(1, 1, Array.from({ length: count }, (_, i) => ({ v: `week ${i + 1}` })));
  s.line(2, 1, Array.from({ length: count }, (_, i) => ({ v: 100 + i })));
  return s;
}
const bookOf = (s: XSheet): Uint8Array => writeXlsx({ title: "Dowels", sheets: [s], names: [], date1904: false });

const FIRST_FONT = '<font><sz val="11"/><color theme="1"/><name val="Calibri"/><family val="2"/><scheme val="minor"/></font>';

it("keeps the last column on the page where the default font is one drawn wider", async () => {
  for (const [face, size] of [["Aptos Narrow", 11], ["Courier New", 11]] as const) {
    const font = `<font><sz val="${size}"/><name val="${face}"/></font>`;
    const r = await drawn(withPart(bookOf(weeks(9)), "xl/styles.xml", FIRST_FONT, font));
    expect(r.first).toContain('"Dowels" 1 page');
    expect(pageMd(r.made, 1)).toContain("week 9");
  }
}, 120_000);

it("keeps a picture beside the table on the table's page", async () => {
  const s = weeks(3);
  s.pictures.push({ name: "Picture 1", descr: "a square", png: framedSquarePng(40, 8, 31), from: [2, 12], to: [8, 14] });
  const r = await drawn(bookOf(s));
  expect(r.first).toContain('"Dowels" 1 page');
}, 60_000);
