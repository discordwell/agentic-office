// A sheet drawn as PDF pages prints one page wide whatever the workbook's default font, unless it has a column break
// of its own, a scale it fits its page at, or `as set` is asked; and the receipt gives the size its words came out at.
// Seen through a stand-in soffice; pdf-sheet-width.harness.ts runs the real one.
import { dirname, join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { writeXlsx, XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { modelOf } from "@agentic-office/service/folder/xlsx";
import { withPart } from "./testing/book-part.ts";
import { cannedSoffice, removeCanned } from "./testing/canned-soffice.ts";
import { besides, removeFolders, textPdf } from "./testing/page-files.ts";

afterEach(() => {
  removeFolders();
  removeCanned();
});

const SHEET = "xl/worksheets/sheet1.xml";

/** Nine columns of the default width, which fill a Letter page's width about to its edge. */
function nineWeeks(): Uint8Array {
  const s = new XSheet("Dowels");
  s.line(1, 1, Array.from({ length: 9 }, (_, i) => ({ v: `week ${i + 1}` })));
  s.line(2, 1, Array.from({ length: 9 }, (_, i) => ({ v: 100 + i })));
  return writeXlsx({ title: "Dowels", sheets: [s], names: [], date1904: false });
}

async function drawn(book: Uint8Array, pt: number, ask = "") {
  const draw = ["week 1", "week 2", "week 3"].map((t, i) => `BT /F1 ${pt} Tf ${72 + i * 90} 700 Td (${t}) Tj ET`);
  const office = cannedSoffice([textPdf([{ lines: [], draw: draw.join("\n") }])]);
  const path = besides({ "dowels.xlsx": book })["dowels.xlsx"] ?? "";
  const said = await runAo(["new", join(dirname(path), "dowels.pdf"), "--from", `${path}${ask}`], office.env);
  expect(said.exit).toBe(0);
  const sent = modelOf(office.sent()[0] ?? new Uint8Array());
  if (typeof sent === "string") throw new Error(sent);
  return {
    onePageWide: sent.model.sheets[0]?.print.fitWidth,
    receipt: said.text.split(".ao/ holds the PDF as text")[0] ?? "",
  };
}

it("sets a sheet one page wide, so that no wider face or default font puts its last column on another page", async () => {
  const r = await drawn(nineWeeks(), 11);
  expect(r.onePageWide).toBe(true);
  expect(r.receipt).not.toContain("Scaled");
}, 60_000);

it("leaves a sheet with a column break, one with a scale of its own that fits, and one asked as set", async () => {
  const end = "</sheetData>";
  const breaks = `${end}<colBreaks count="1" manualBreakCount="1"><brk id="4" max="1048575" man="1"/></colBreaks>`;
  const scale = `${end}<pageSetup scale="70" orientation="portrait"/>`;
  expect((await drawn(withPart(nineWeeks(), SHEET, end, breaks), 11)).onePageWide).toBe(false);
  expect((await drawn(withPart(nineWeeks(), SHEET, end, scale), 7.7)).onePageWide).toBe(false);
  expect((await drawn(nineWeeks(), 11, " · as set")).onePageWide).toBe(false);
}, 60_000);

it("says the percent and the size the words are drawn at, and that words under 7 pt are too small to read", async () => {
  // The sheet's words are 11 pt: drawn at 8.8 pt they are at 80%, at 5.5 pt at 50%.
  const fair = await drawn(nineWeeks(), 8.8);
  expect(fair.receipt).toContain('"Dowels" to about 80% (`· as set` keeps the file\'s own scale and page breaks)');
  const small = await drawn(nineWeeks(), 5.5);
  expect(small.receipt).toContain(
    '"Dowels" to about 50%, most of its words at 5.5 pt, too small to read on paper (`· as set` keeps',
  );
  const own = await drawn(nineWeeks(), 5.5, " · as set");
  expect(own.receipt).toContain('As the file sets it: "Dowels" has most of its words at 5.5 pt, too small to read on paper.');
}, 60_000);
