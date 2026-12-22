// A made-up store's workbook for tests of a sheet made a list: codes with first zeros, a price, a share, days, words
// with a comma, a quote and a line break, formulas, a hidden column and row, a title above the header, a second sheet.
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { bookFile } from "./books.ts";

const day = (v: number, numFmt: string) => ({ v, s: { numFmt } });

/** Sheet "Stock": the header in row 1, then three rows, D their value in all; column E and row 3 can be hidden. */
export function stockSheet(hidden = false): XSheet {
  const s = new XSheet("Stock");
  s.line(1, 1, ["Code", "Item", "Price", "In all", "Cost", "Share", "Seen", "Size", "Bin"].map((v) => ({ v, s: { font: { bold: true } } })));
  s.line(2, 1, [
    { v: "0073" }, { v: 'Shackle, 1/2" bow' }, { v: 4.5, s: { numFmt: '"£"#,##0.00' } }, { f: "C2*1250", v: 5625, s: { numFmt: "#,##0" } },
    { v: 1.25 }, { v: 0.125, s: { numFmt: "0.0%" } }, day(46146, "d mmm yyyy"), { v: "1-2" }, { v: 42, s: { numFmt: "0000" } },
  ]);
  s.line(3, 1, [
    { v: "0074" }, { v: "Rope,\n40 m" }, { v: 1234.5678, s: { numFmt: '"£"#,##0.00' } }, { f: "C3*3", v: 3703.7034, s: { numFmt: "#,##0" } },
    { v: 900 }, { v: 0.07, s: { numFmt: "0.0%" } }, day(46147.375, "d mmm yyyy h:mm"), { v: "Large" }, { v: 7, s: { numFmt: "0000" } },
  ]);
  s.line(4, 1, [{ v: "0075" }, { v: "Café sign" }, { v: 0.1 + 0.2 }, { f: "C4/0", v: { error: "#DIV/0!" } }, null, null, null, { v: "=A1" }, null]);
  if (hidden) {
    s.cols.push({ min: 5, max: 5, width: 9, hidden: true });
    s.hiddenRows.add(3);
  }
  return s;
}

/** Sheet "Berths": a title and a blank row above the header in row 3, in columns B to D. */
export function berthSheet(): XSheet {
  const s = new XSheet("Berths");
  s.line(1, 2, [{ v: "Berths at Skelder" }]);
  s.line(3, 2, [{ v: "Berth" }, { v: "Depth" }, { v: "Open for" }]);
  s.line(4, 2, [{ v: "North" }, { v: 3.2 }, { v: 1.5625, s: { numFmt: "[h]:mm" } }]);
  s.line(5, 2, [{ v: "South" }, { v: 4 }, { v: 0.375, s: { numFmt: "h:mm" } }]);
  s.merges.push("B1:D1");
  return s;
}

export const stockBook = (sheets: readonly XSheet[], name = "store.xlsx"): string => bookFile(name, sheets);
