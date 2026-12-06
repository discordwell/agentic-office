// A rates form: label and value pairs as named inputs (a form region), a region code with leading zeros, a rich-text
// instruction, notes on two inputs, a decimal validation, merged section titles, a tier table, outputs that read the
// names, an external and an internal hyperlink, and a Schedule sheet whose fees read the inputs.
import { absolute, XSheet, type XBook } from "../book.ts";
import { draw, serial2026 } from "../random.ts";
import type { Family } from "./family.ts";

export const rates: Family = (spec) => {
  const d = draw(spec.seed);
  const tiers = Math.max(3, Math.min(spec.rows, 12));
  const base = d.int(20, 60);
  const growth = d.pick([0.03125, 0.0625, 0.09375]);
  const step = d.int(1, 5);
  const s = new XSheet("Rates");
  s.put(1, 1, { v: "Water and sewer rates, FY27", s: "title" });
  s.merges.push("A1:D1");
  s.put(3, 1, { v: "Inputs", s: "header" });
  s.merges.push("A3:B3");
  s.line(4, 1, [{ v: "Base fee" }, { v: base, s: "moneyInput" }]);
  s.line(5, 1, [{ v: "Growth" }, { v: growth, s: "percentInput" }]);
  s.line(6, 1, [{ v: "Monthly step" }, { v: step, s: "moneyInput" }]);
  s.line(7, 1, [{ v: "Effective" }, { v: serial2026(d.int(90, 200)), s: "date" }]);
  s.line(8, 1, [{ v: "Region code" }, { v: String(d.int(1, 99)).padStart(3, "0"), s: "code" }]);
  s.line(9, 1, [
    { v: "Instructions" },
    { runs: [{ text: "Enter rates in " }, { text: "blue", bold: true }, { text: " cells only." }] },
  ]);
  s.notes.push(
    { ref: "B4", author: "Utilities", text: "Set by the rate study." },
    { ref: "B5", author: "Utilities", text: "Council caps growth at 10%." },
  );
  s.validations.push({ sqref: "B5", type: "decimal", formula1: "0", formula2: "0.1" });
  s.put(11, 1, { v: "Tiers", s: "header" });
  s.merges.push("A11:D11");
  s.line(
    12,
    1,
    ["Tier", "From", "To", "Rate"].map((v) => ({ v, s: "header" as const })),
  );
  let from = 0;
  for (let i = 0; i < tiers; i++) {
    const width = d.int(5, 20) * 1000;
    s.line(13 + i, 1, [
      { v: `Tier ${i + 1}` },
      { v: from, s: "integer" },
      { v: from + width - 1, s: "integer" },
      { v: d.int(8, 40) / 8, s: "decimal" },
    ]);
    from += width;
  }
  const out = 14 + tiers;
  const fees = Array.from({ length: 12 }, (_, m) => base + step * m);
  s.put(out, 1, { v: "Outputs", s: "header" });
  s.merges.push(`A${out}:B${out}`);
  s.line(out + 1, 1, [
    { v: "Next year base" },
    { f: "BaseFee*(1+Growth)", v: base * (1 + growth), s: "money" },
  ]);
  s.line(out + 2, 1, [
    { v: "Annual fees" },
    { f: "SUM(Schedule!B2:B13)", v: fees.reduce((a, b) => a + b, 0), s: "money" },
  ]);
  s.hyperlinks.push(
    {
      ref: `A${out + 4}`,
      display: "Rate study (source)",
      target: "https://example.org/rates/fy27",
    },
    { ref: `A${out + 5}`, display: "Back to tiers", location: "Rates!A11" },
  );
  s.line(out + 4, 1, [{ v: "Rate study (source)" }]);
  s.line(out + 5, 1, [{ v: "Back to tiers" }]);
  s.cols.push({ min: 1, max: 1, width: 22 }, { min: 2, max: 4, width: 14 });
  const sched = new XSheet("Schedule");
  sched.line(1, 1, [
    { v: "Month", s: "header" },
    { v: "Fee", s: "header" },
  ]);
  fees.forEach((fee, m) => {
    sched.line(m + 2, 1, [{ v: m + 1 }, { f: `BaseFee+Step*(A${m + 2}-1)`, v: fee, s: "money" }]);
  });
  sched.line(14, 1, [
    { v: "Total", s: "header" },
    { f: "SUM(B2:B13)", v: fees.reduce((a, b) => a + b, 0), s: "total" },
  ]);
  const book: XBook = {
    title: "FY27 rates",
    sheets: [s, sched],
    names: [
      { name: "BaseFee", formula: `Rates!${absolute(4, 2, 4, 2)}` },
      { name: "Growth", formula: `Rates!${absolute(5, 2, 5, 2)}` },
      { name: "Step", formula: `Rates!${absolute(6, 2, 6, 2)}` },
    ],
    date1904: false,
  };
  return {
    book,
    shape: "regular",
    regions: {
      inputs: {
        sheet: "Rates",
        range: "A4:B9",
        title: ["A1", "A3"],
        header: null,
        data: { first: 4, last: 9 },
        totals: [],
        key: 1,
        source: "form",
      },
      tiers: {
        sheet: "Rates",
        range: `A12:D${12 + tiers}`,
        title: ["A11"],
        header: { first: 12, last: 12 },
        data: { first: 13, last: 12 + tiers },
        totals: [],
        key: 1,
        source: "detected",
      },
      outputs: {
        sheet: "Rates",
        range: `A${out + 1}:B${out + 2}`,
        title: [`A${out}`],
        header: null,
        data: { first: out + 1, last: out + 2 },
        totals: [],
        key: 1,
        source: "form",
      },
      schedule: {
        sheet: "Schedule",
        range: "A1:B14",
        title: [],
        header: { first: 1, last: 1 },
        data: { first: 2, last: 13 },
        totals: [14],
        key: null,
        source: "detected",
      },
    },
    rows: { "tier.1": { sheet: "Rates", row: 13, label: "Tier 1" } },
    cells: {
      "inputs.base_fee": "Rates!B4",
      "inputs.growth": "Rates!B5",
      "outputs.annual": `Rates!B${out + 2}`,
      "inputs.region_code": "Rates!B8",
    },
    codes: ["Rates!B8"],
    departures: [],
  };
};
