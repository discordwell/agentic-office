// An irregular model: a merged title, a merged note, label and value pairs in scattered columns, a block of numbers
// with no header, totals beside it, a column that mixes text and numbers, a hidden scratch row and a Notes sheet of
// free text. Every value is a quarter, so sums are exact.
import { XSheet, type XBook } from "../book.ts";
import { draw, serial2026 } from "../random.ts";
import type { Family } from "./family.ts";

export const irregular: Family = (spec) => {
  const d = draw(spec.seed);
  const s = new XSheet("Plan");
  s.put(1, 1, { v: "Depot relocation plan", s: "title" });
  s.merges.push("A1:E1");
  s.put(3, 1, { v: "Notes", s: "italic" });
  s.put(4, 1, { v: "Phase one moves fleet storage; phase two moves the offices and the yard." });
  s.merges.push("A4:E4");
  const budget = d.int(20, 90) * 10000;
  const contingency = d.pick([0.125, 0.25]);
  s.line(7, 2, [
    { v: "Budget" },
    { v: budget, s: "moneyInput" },
    null,
    { v: "Owner" },
    { v: "Facilities" },
  ]);
  s.line(8, 2, [
    { v: "Contingency" },
    { v: contingency, s: "percentInput" },
    null,
    { v: "Start" },
    { v: serial2026(d.int(60, 300)), s: "date" },
  ]);
  s.put(9, 1, { v: "Old figures, superseded" });
  s.hiddenRows.add(9);
  const rows = Math.max(3, Math.min(spec.rows, 8));
  let total = 0;
  for (let r = 0; r < rows; r++)
    for (let c = 0; c < 3; c++) {
      const v = d.int(4, 400) * 250;
      total += v;
      s.put(11 + r, 1 + c, { v, s: "money" });
    }
  s.put(11, 4, { f: `SUM(A11:C${10 + rows})`, v: total, s: "total" });
  s.put(12, 4, { f: "C7*(1+C8)", v: budget * (1 + contingency), s: "money" });
  const mixed: (string | number)[] = ["n/a", d.int(1, 40), "TBD", d.int(1, 40) / 4];
  mixed.forEach((v, i) => s.put(11 + i, 6, { v }));
  s.cols.push({ min: 1, max: 3, width: 12 }, { min: 5, max: 5, width: 12 });
  const notes = new XSheet("Notes");
  [
    "Confirm the lease end date with legal.",
    "Yard lighting is in phase two.",
    "Fuel tanks stay until the new site is permitted.",
    "Budget excludes furniture.",
  ].forEach((t, i) => notes.put(i + 1, 1, { v: t }));
  const book: XBook = { title: "Depot plan", sheets: [s, notes], names: [], date1904: false };
  return {
    book,
    shape: "irregular",
    regions: {},
    rows: {},
    cells: {
      budget: "Plan!C7",
      contingency: "Plan!C8",
      "block.total": "Plan!D11",
      "with.contingency": "Plan!D12",
    },
    codes: [],
    departures: [],
  };
};
