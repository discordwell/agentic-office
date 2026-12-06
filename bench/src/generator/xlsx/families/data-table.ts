// Data tables, which few public workbooks hold: a loan's interest from named inputs, a one-variable table of
// interest by rate down a column, and a two-variable table by rate and years. Only each table's first result cell
// stores `<f t="dataTable">`, with the range and its input cells; the others store values (ECMA-376 Part 1). That r1
// is the row input cell and r2 the column input cell of a two-variable table is inferred from the attributes' names.
// Rates are in 32nds, so every value is exact.
import { XSheet, type XBook } from "../book.ts";
import { draw } from "../random.ts";
import type { Family } from "./family.ts";

const RATES = [1, 2, 3, 4, 5].map((k) => k / 32);
const YEARS = [5, 10, 15, 20];

export const dataTable: Family = (spec) => {
  const d = draw(spec.seed);
  const principal = d.int(10, 90) * 5000;
  const rate = d.pick(RATES);
  const years = d.pick(YEARS);
  const s = new XSheet("Loan");
  s.put(1, 1, { v: "Interest by rate and term", s: "title" });
  s.line(3, 1, [{ v: "Principal" }, { v: principal, s: "moneyInput" }]);
  s.line(4, 1, [{ v: "Rate" }, { v: rate, s: "percentInput" }]);
  s.line(5, 1, [{ v: "Years" }, { v: years, s: "integer" }]);
  s.line(6, 1, [{ v: "Interest" }, { f: "B3*B4*B5", v: principal * rate * years, s: "money" }]);
  s.line(3, 4, [
    { v: "Rate", s: "header" },
    { v: "Interest", s: "header" },
  ]);
  s.put(4, 5, { f: "B6", v: principal * rate * years, s: "money" });
  RATES.forEach((r, i) => {
    const row = 5 + i;
    s.put(row, 4, { v: r, s: "percent" });
    const v = principal * r * years;
    s.put(
      row,
      5,
      i === 0
        ? {
            v,
            s: "money",
            store: { kind: "dataTable", ref: "E5:E9", r1: "B4", r2: null, dt2D: false, dtr: false },
          }
        : { v, s: "money", member: true },
    );
  });
  s.put(3, 7, { v: "Interest by rate (down) and years (across)", s: "header" });
  s.put(4, 7, { f: "B6", v: principal * rate * years, s: "money" });
  YEARS.forEach((y, j) => s.put(4, 8 + j, { v: y, s: "integer" }));
  RATES.forEach((r, i) => {
    s.put(5 + i, 7, { v: r, s: "percent" });
    YEARS.forEach((y, j) => {
      const v = principal * r * y;
      s.put(
        5 + i,
        8 + j,
        i === 0 && j === 0
          ? {
              v,
              s: "money",
              store: { kind: "dataTable", ref: "H5:K9", r1: "B5", r2: "B4", dt2D: true, dtr: true },
            }
          : { v, s: "money", member: true },
      );
    });
  });
  s.cols.push({ min: 1, max: 1, width: 14 }, { min: 7, max: 7, width: 12 });
  const book: XBook = { title: "Loan tables", sheets: [s], names: [], date1904: false };
  return {
    book,
    shape: "regular",
    regions: {
      inputs: {
        sheet: "Loan",
        range: "A3:B6",
        title: ["A1"],
        header: null,
        data: { first: 3, last: 6 },
        totals: [],
        key: 1,
        source: "form",
      },
      one_variable: {
        sheet: "Loan",
        range: "D3:E9",
        title: [],
        header: { first: 3, last: 3 },
        data: { first: 4, last: 9 },
        totals: [],
        key: null,
        source: "detected",
      },
    },
    rows: {},
    cells: {
      interest: "Loan!B6",
      "one.first": "Loan!E5",
      "two.first": "Loan!H5",
      "input.rate": "Loan!B4",
      "input.years": "Loan!B5",
    },
    codes: [],
    departures: [],
  };
};
