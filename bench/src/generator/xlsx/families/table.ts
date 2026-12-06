// An Excel table (ECMA-376 Part 1): Orders, with a header, a calculated Amount column, a totals row and structured
// references outside it; and Returns, a table with no totals row, where a row added after its last data row joins
// it. Prices are in eighths, so every amount and total is exact.
import { XSheet, type XBook } from "../book.ts";
import { draw, PRODUCTS, REGIONS } from "../random.ts";
import type { Family } from "./family.ts";

const AMOUNT = "Orders[[#This Row],[Qty]]*Orders[[#This Row],[Unit price]]";

export const table: Family = (spec) => {
  const d = draw(spec.seed);
  const n = Math.max(4, spec.rows);
  const first = 4;
  const last = first + n - 1;
  const totals = last + 1;
  const s = new XSheet("Orders");
  s.put(1, 1, { v: "Orders, third quarter", s: "title" });
  const heads = ["Order", "Region", "Product", "Qty", "Unit price", "Amount"];
  s.line(
    3,
    1,
    heads.map((v) => ({ v, s: "header" as const })),
  );
  let qty = 0;
  let amount = 0;
  let north = 0;
  const ids: string[] = [];
  for (let i = 0; i < n; i++) {
    const r = first + i;
    const id = `SO-${1001 + i}`;
    ids.push(id);
    const region = d.pick(REGIONS);
    const q = d.int(1, 40);
    const price = d.int(40, 4000) / 8;
    qty += q;
    amount += q * price;
    if (region === "North") north += q * price;
    s.line(r, 1, [
      { v: id },
      { v: region },
      { v: d.pick(PRODUCTS) },
      { v: q, s: "integer" },
      { v: price, s: "decimal" },
      { f: AMOUNT, v: q * price, s: "decimal" },
    ]);
  }
  s.line(totals, 1, [
    { v: "Total" },
    null,
    null,
    { f: "SUBTOTAL(109,Orders[Qty])", v: qty, s: "integer" },
    null,
    { f: "SUBTOTAL(109,Orders[Amount])", v: amount, s: "decimal" },
  ]);
  s.tables.push({
    name: "Orders",
    ref: `A3:F${totals}`,
    totals: true,
    columns: [
      { name: "Order", totalsLabel: "Total" },
      { name: "Region" },
      { name: "Product" },
      { name: "Qty", totalsFunction: "sum" },
      { name: "Unit price" },
      { name: "Amount", calculated: AMOUNT, totalsFunction: "sum" },
    ],
  });
  s.line(3, 8, [
    { v: "North amount" },
    { f: 'SUMIF(Orders[Region],"North",Orders[Amount])', v: north, s: "decimal" },
  ]);
  s.line(4, 8, [{ v: "Orders" }, { f: "COUNTA(Orders[Order])", v: n }]);
  const returns = new XSheet("Returns");
  returns.line(
    1,
    1,
    ["Order", "Qty", "Reason"].map((v) => ({ v, s: "header" as const })),
  );
  const m = Math.max(2, Math.floor(n / 4));
  for (let i = 0; i < m; i++)
    returns.line(i + 2, 1, [
      { v: ids[i * 2] ?? "SO-1001" },
      { v: d.int(1, 3), s: "integer" },
      { v: d.pick(["Damaged", "Wrong item", "Late"]) },
    ]);
  returns.tables.push({
    name: "Returns",
    ref: `A1:C${m + 1}`,
    totals: false,
    columns: [{ name: "Order" }, { name: "Qty" }, { name: "Reason" }],
  });
  const book: XBook = { title: "Orders", sheets: [s, returns], names: [], date1904: false };
  return {
    book,
    shape: "regular",
    regions: {
      orders: {
        sheet: "Orders",
        range: `A3:F${totals}`,
        title: ["A1"],
        header: { first: 3, last: 3 },
        data: { first, last },
        totals: [totals],
        key: 1,
        source: "excel_table",
      },
      lookups: {
        sheet: "Orders",
        range: "H3:I4",
        title: [],
        header: null,
        data: { first: 3, last: 4 },
        totals: [],
        key: 8,
        source: "form",
      },
      returns: {
        sheet: "Returns",
        range: `A1:C${m + 1}`,
        title: [],
        header: { first: 1, last: 1 },
        data: { first: 2, last: m + 1 },
        totals: [],
        key: null,
        source: "excel_table",
      },
    },
    rows: {
      first: { sheet: "Orders", row: first, label: ids[0] ?? "" },
      last: { sheet: "Orders", row: last, label: ids.at(-1) ?? "" },
    },
    cells: { "orders.total_amount": `Orders!F${totals}`, "orders.north": "Orders!I3" },
    codes: [],
    departures: [],
  };
};
