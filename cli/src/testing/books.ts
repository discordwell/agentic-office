// Small workbooks of a fault's shape for ao's tests, written by the workbook generator, each into a folder of its own:
// a block whose formula column stops short of its last rows, numbers shown with fewer digits than they hold, text
// that a count of characters takes for cut off, and formulas that take an engine seconds.
import { writeXlsx, XSheet, type XBook } from "@agentic-office/bench/generator/xlsx";
import { written } from "./files.ts";

/** The sheets as `name`, with the names they define, written into a folder of their own. */
export const bookFile = (name: string, sheets: readonly XSheet[], names: XBook["names"] = []): string =>
  written(name, writeXlsx({ title: name, sheets, names, date1904: false }));

/**
 * Sheet "Items": a bold, filled header row, then `rows` rows of units and price; Value = units × price, with its
 * stored value, in the first `valued` rows only, under a highlight when it passes 100.
 */
export function shortColumn(rows: number, valued: number): XSheet {
  const s = new XSheet("Items");
  const head = { font: { bold: true }, fill: "E2EFDA" };
  s.line(1, 1, [
    { v: "Units", s: head },
    { v: "Price", s: head },
    { v: "Value", s: head },
  ]);
  for (let r = 2; r <= rows + 1; r++) {
    const [units, price] = [r * 3, 10 + (r % 7)];
    s.line(r, 1, [{ v: units }, { v: price }]);
    if (r <= valued + 1) s.put(r, 3, { f: `A${r}*B${r}`, v: units * price });
  }
  s.conditional.push({ sqref: `C2:C${valued + 1}`, formula: "C2>100", dxf: "good" });
  return s;
}

/** Sheet "Ledger": B2 holds 2,566,828.29 and shows it as a whole number; C2 holds 0.12537 and shows 12.5%. */
export function roundedShown(): XSheet {
  const s = new XSheet("Ledger");
  s.line(1, 1, [{ v: "Account" }, { v: "Balance" }, { v: "Rate" }]);
  s.line(2, 1, [
    { v: "Cash" },
    { v: 2566828.29, s: { numFmt: "#,##0" } },
    { v: 0.12537, s: { numFmt: "0.0%" } },
  ]);
  return s;
}

/**
 * Sheet "Notes": column A 24 wide holds texts with a value beside each in B. A2's text, all small letters, is about
 * 22 digits wide in Calibri 11, so it shows whole; a count of its 28 characters makes it 25.
 */
export function narrowText(): XSheet {
  const s = new XSheet("Notes");
  s.cols.push({ min: 1, max: 1, width: 24 });
  s.line(1, 1, [{ v: "Note" }, { v: "Count" }]);
  s.line(2, 1, [{ v: "seasonal sales across rivers" }, { v: 4 }]);
  s.line(3, 1, [{ v: "short" }, { v: 7 }]);
  return s;
}

/**
 * Sheet "Data": `rows` rows of a key and an amount, each counting its key's rows over the whole column, with stored
 * values: an engine works through rows × rows comparisons, so a few thousand rows take seconds.
 */
export function slowBook(rows: number): XSheet {
  const s = new XSheet("Data");
  s.line(1, 1, [{ v: "Key" }, { v: "Amount" }, { v: "Count" }, { v: "Double" }]);
  const keys = Array.from({ length: rows }, (_, i) => `K${i % 97}`);
  const counts = new Map<string, number>();
  for (const k of keys) counts.set(k, (counts.get(k) ?? 0) + 1);
  keys.forEach((key, i) => {
    const r = i + 2;
    s.line(r, 1, [
      { v: key },
      { v: i + 1 },
      { f: `COUNTIF($A$2:$A$${rows + 1},A${r})`, v: counts.get(key) ?? 0 },
      { f: `B${r}*2`, v: (i + 1) * 2 },
    ]);
  });
  return s;
}

const SUPPLIERS = ["North", "South", "East", "West", "Central", "Coast"];

/**
 * Sheets "Items", "Suppliers" and "Lists", the shape of a book whose extract sheet a person builds with SMALL and
 * INDEX: `rows` items, each with a supplier, a price, a quantity to order (one item in 15 orders), its value, and a
 * sort key that puts the items to order by supplier. Lists names the suppliers and the list's header. listLines adds
 * the extract.
 */
export function orderBook(rows: number): XSheet[] {
  const items = new XSheet("Items");
  items.line(
    1,
    1,
    ["Code", "Name", "Group", "Supplier", "Price", "Qty", "Value", "Key"].map((v) => ({ v })),
  );
  const last = rows + 1;
  for (let r = 2; r <= last; r++) {
    const s = r % SUPPLIERS.length;
    const [price, qty] = [5 + (r % 11) * 1.5, r % 15 === 0 ? (r % 7) + 1 : 0];
    items.line(r, 1, [
      { v: `C-${10_000 + r}` },
      { v: `Item ${r}` },
      { v: `Group ${r % 9}` },
      { v: SUPPLIERS[s] ?? "" },
      { v: price },
      { v: qty },
      { f: `E${r}*F${r}`, v: price * qty },
      {
        f: `IF(F${r}>0,MATCH(D${r},Suppliers!$A$2:$A$7,0)*10000+ROW(),"")`,
        v: qty > 0 ? (s + 1) * 10_000 + r : "",
      },
    ]);
  }
  const suppliers = new XSheet("Suppliers");
  suppliers.line(1, 1, [{ v: "Supplier" }, { v: "Minimum" }]);
  SUPPLIERS.forEach((v, i) => suppliers.line(i + 2, 1, [{ v }, { v: 100 * (i + 1) }]));
  const lists = new XSheet("Lists");
  lists.line(1, 1, [{ v: "Orders" }]);
  lists.line(3, 1, [{ v: "Supplier" }, { v: "Lines" }, { v: "Value" }]);
  SUPPLIERS.forEach((v, i) => lists.line(i + 4, 1, [{ v }]));
  lists.line(10, 1, [{ v: "Total" }]);
  lists.line(
    13,
    1,
    ["Supplier", "Code", "Name", "Qty", "Price", "Value", "Row"].map((v) => ({ v })),
  );
  return [items, suppliers, lists];
}

/**
 * The lines a save adds to orderBook's Lists sheet: lines and value per supplier, their total, and a list of `rows`
 * rows, each row's item found with SMALL over the sort key and its fields read with INDEX, empty past the total.
 */
export function listLines(rows: number, items: number = rows): string[] {
  const last = items + 1;
  const end = 13 + rows;
  const field = (c: string, col: string): string =>
    `${c}14:${c}${end}: =IF($G14="","",INDEX(Items!$${col}$1:$${col}$${last},$G14))`;
  return [
    `B4:B9: =COUNTIFS(Items!$D$2:$D$${last},$A4,Items!$F$2:$F$${last},">0")`,
    `C4:C9: =SUMIFS(Items!$G$2:$G$${last},Items!$D$2:$D$${last},$A4)`,
    "B10: =SUM(B4:B9)",
    `G14:G${end}: =IF(ROWS(G$14:G14)>$B$10,"",MOD(SMALL(Items!$H$2:$H$${last},ROWS(G$14:G14)),10000))`,
    field("A", "D"),
    field("B", "A"),
    field("C", "B"),
    field("D", "F"),
    field("E", "E"),
    field("F", "G"),
  ];
}

/** Sheet `name`: a header, then `rows` rows of six numbers, columns A to F: a large book that holds no formula. */
export function wideBook(rows: number, name = "Data"): XSheet {
  const s = new XSheet(name);
  s.line(
    1,
    1,
    ["A", "B", "C", "D", "E", "F"].map((v) => ({ v })),
  );
  for (let r = 2; r <= rows + 1; r++)
    s.line(
      r,
      1,
      Array.from({ length: 6 }, (_, c) => ({ v: r * (c + 1) })),
    );
  return s;
}
