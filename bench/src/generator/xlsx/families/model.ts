// A multi-sheet model with names: Inputs as named cells, a Calc sheet of five years whose formulas read the names and
// each other, a Summary that reads Calc across sheets, a chart of net by year, a local name and a print area on
// Summary, an x14 highlight that reads Calc, and a very hidden Lists sheet behind a name. Inputs are dyadic, so every
// value is exact and any engine's sum of it agrees.
import { absolute, XSheet, type XBook } from "../book.ts";
import { columnName } from "../a1.ts";
import { draw } from "../random.ts";
import type { Family } from "./family.ts";

const YEARS = 5;
const ITEMS = ["Year", "Revenue", "Costs", "Margin", "Tax", "Net"];

function inputsSheet(v: {
  growth: number;
  tax: number;
  start: number;
  revenue: number;
  share: number;
}): XSheet {
  const s = new XSheet("Inputs");
  s.put(1, 1, { v: "Five-year model", s: "title" });
  s.line(3, 1, [{ v: "Growth rate" }, { v: v.growth, s: "percentInput" }]);
  s.line(4, 1, [{ v: "Tax rate" }, { v: v.tax, s: "percentInput" }]);
  s.line(5, 1, [{ v: "Start year" }, { v: v.start }]);
  s.line(6, 1, [{ v: "Opening revenue" }, { v: v.revenue, s: "moneyInput" }]);
  s.line(7, 1, [{ v: "Cost share" }, { v: v.share, s: "percentInput" }]);
  return s;
}

function calcSheet(v: {
  growth: number;
  tax: number;
  start: number;
  revenue: number;
  share: number;
}): {
  sheet: XSheet;
  net: number[];
  margin: number[];
  revenue: number[];
} {
  const s = new XSheet("Calc");
  s.put(1, 1, { v: "Calculation", s: "title" });
  s.line(3, 1, [
    { v: "Item", s: "header" },
    ...Array.from({ length: YEARS }, (_, i) => ({ v: `Y${i + 1}`, s: "header" as const })),
  ]);
  ITEMS.forEach((item, i) => s.put(4 + i, 1, { v: item }));
  const revenue: number[] = [];
  const net: number[] = [];
  const margin: number[] = [];
  for (let y = 0; y < YEARS; y++) {
    const c = columnName(2 + y);
    const p = columnName(1 + y);
    const rev = y === 0 ? v.revenue : (revenue[y - 1] ?? 0) * (1 + v.growth);
    const cost = rev * v.share;
    const m = rev - cost;
    const tax = m * v.tax;
    revenue.push(rev);
    margin.push(m);
    net.push(m - tax);
    s.put(4, 2 + y, { f: y === 0 ? "StartYear" : `${p}4+1`, v: v.start + y });
    s.put(5, 2 + y, { f: y === 0 ? "Revenue0" : `${p}5*(1+GrowthRate)`, v: rev, s: "money" });
    s.put(6, 2 + y, { f: `${c}5*CostShare`, v: cost, s: "money" });
    s.put(7, 2 + y, { f: `${c}5-${c}6`, v: m, s: "money" });
    s.put(8, 2 + y, { f: `${c}7*TaxRate`, v: tax, s: "money" });
    s.put(9, 2 + y, { f: `${c}7-${c}8`, v: m - tax, s: "money" });
  }
  s.freeze = { rows: 3, cols: 1 };
  s.conditional.push({ sqref: "B9:F9", formula: "B9<0", dxf: "alert" });
  return { sheet: s, net, margin, revenue };
}

export const model: Family = (spec) => {
  const d = draw(spec.seed);
  const v = {
    growth: 0.0625,
    tax: d.pick([0.125, 0.25]),
    start: 2027,
    revenue: 65536 * d.int(1, 9),
    share: d.pick([0.375, 0.5, 0.625]),
  };
  const calc = calcSheet(v);
  const sum = calc.net.reduce((a, b) => a + b, 0);
  const s = new XSheet("Summary");
  s.put(1, 1, { v: "Summary", s: "title" });
  s.line(3, 1, [{ v: "Total net" }, { f: "SUM(Calc!B9:F9)", v: sum, s: "money" }]);
  s.line(4, 1, [
    { v: "Average margin" },
    { f: "AVERAGE(Calc!B7:F7)", v: calc.margin.reduce((a, b) => a + b, 0) / YEARS, s: "money" },
  ]);
  s.line(5, 1, [
    { v: "Final year revenue" },
    { f: "Calc!F5", v: calc.revenue.at(-1) ?? 0, s: "money" },
  ]);
  s.line(6, 1, [{ v: "Years" }, { f: "COUNT(Calc!B4:F4)", v: YEARS }]);
  s.x14Conditional.push({ sqref: "B3", formula: "Calc!$F$9<0", dxf: "bold" });
  s.chart = {
    title: "Net by year",
    from: [3, 2],
    to: [10, 16],
    series: [{ name: "Calc!$A$9", cat: "Calc!$B$3:$F$3", val: "Calc!$B$9:$F$9" }],
    cache: [{ cat: Array.from({ length: YEARS }, (_, i) => `Y${i + 1}`), val: calc.net }],
  };
  const lists = new XSheet("Lists");
  lists.state = "veryHidden";
  ["Scenario", "Base", "Low", "High"].forEach((x, i) => lists.put(i + 1, 1, { v: x }));
  const book: XBook = {
    title: "Five-year model",
    sheets: [inputsSheet(v), calc.sheet, s, lists],
    names: [
      { name: "GrowthRate", formula: `Inputs!${absolute(3, 2, 3, 2)}` },
      { name: "TaxRate", formula: `Inputs!${absolute(4, 2, 4, 2)}` },
      { name: "StartYear", formula: `Inputs!${absolute(5, 2, 5, 2)}` },
      { name: "Revenue0", formula: `Inputs!${absolute(6, 2, 6, 2)}` },
      { name: "CostShare", formula: `Inputs!${absolute(7, 2, 7, 2)}` },
      { name: "Scenarios", formula: `Lists!${absolute(2, 1, 4, 1)}` },
      { name: "Report", formula: `Summary!${absolute(3, 1, 6, 2)}`, local: 2 },
      { name: "_xlnm.Print_Area", formula: `Summary!${absolute(1, 1, 6, 2)}`, local: 2 },
    ],
    date1904: false,
  };
  return {
    book,
    shape: "regular",
    regions: {
      inputs: {
        sheet: "Inputs",
        range: "A3:B7",
        title: ["A1"],
        header: null,
        data: { first: 3, last: 7 },
        totals: [],
        key: 1,
        source: "form",
      },
      calc: {
        sheet: "Calc",
        range: "A3:F9",
        title: ["A1"],
        header: { first: 3, last: 3 },
        data: { first: 4, last: 9 },
        totals: [],
        key: 1,
        source: "detected",
      },
      summary: {
        sheet: "Summary",
        range: "A3:B6",
        title: ["A1"],
        header: null,
        data: { first: 3, last: 6 },
        totals: [],
        key: 1,
        source: "form",
      },
    },
    rows: {
      net: { sheet: "Calc", row: 9, label: "Net" },
      revenue: { sheet: "Calc", row: 5, label: "Revenue" },
    },
    cells: {
      "summary.total_net": "Summary!B3",
      "inputs.growth": "Inputs!B3",
      "calc.net.y5": "Calc!F9",
    },
    codes: [],
    departures: [],
  };
};
