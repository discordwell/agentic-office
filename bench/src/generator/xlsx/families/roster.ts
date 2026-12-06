// A roster with codes: staff codes as text with leading zeros, invented names as
// inline strings, a unit picked from a hidden sheet through an x14 list validation, start dates, an active flag,
// hours under a whole-number validation, a rate and a weekly pay formula per row. A filter over the header, a hidden
// badge column, a frozen header, and a lookup of a missing code that stores #N/A.
import { absolute, XSheet, type XBook } from "../book.ts";
import { draw, personName, serial2026, UNITS } from "../random.ts";
import type { Family } from "./family.ts";

const HEADS = [
  "Code",
  "Name",
  "Unit",
  "Start date",
  "Active",
  "Hours",
  "Rate",
  "Weekly pay",
  "Badge",
];

export const roster: Family = (spec) => {
  const d = draw(spec.seed);
  const n = Math.max(4, spec.rows);
  const last = n + 1;
  const s = new XSheet("Roster");
  s.line(
    1,
    1,
    HEADS.map((v) => ({ v, s: "header" as const })),
  );
  const codes = d.shuffle([...Array(900).keys()]).slice(0, n);
  const names: string[] = [];
  for (let i = 0; i < n; i++) {
    const r = i + 2;
    const name = personName(d);
    names.push(name);
    const hours = d.int(16, 40);
    const rate = d.int(88, 200) / 4;
    s.line(r, 1, [
      { v: String(100 + (codes[i] ?? i)).padStart(5, "0"), s: "code" },
      { v: name, inline: true },
      { v: d.pick(UNITS) },
      { v: serial2026(-d.int(30, 3000)), s: "date" },
      { v: d.next() > 0.15 },
      { v: hours, s: "integer" },
      { v: rate, s: "decimal" },
      { f: `F${r}*G${r}`, v: hours * rate, s: "decimal" },
      { v: 40000 + d.int(0, 9999) },
    ]);
  }
  s.line(1, 11, [{ v: "Missing code", s: "header" }]);
  s.put(2, 11, { f: `VLOOKUP("00000",A2:H${last},2,FALSE)`, v: { error: "#N/A" } });
  s.autoFilter = `A1:I${last}`;
  s.freeze = { rows: 1, cols: 0 };
  s.cols.push({ min: 2, max: 2, width: 24 }, { min: 9, max: 9, width: 10, hidden: true });
  s.validations.push({ sqref: `F2:F${last}`, type: "whole", formula1: "0", formula2: "60" });
  s.x14Validations.push({
    sqref: `C2:C${last}`,
    type: "list",
    formula1: `Units!${absolute(2, 1, UNITS.length + 1, 1)}`,
  });
  const units = new XSheet("Units");
  units.state = "hidden";
  units.put(1, 1, { v: "Unit", s: "header" });
  UNITS.forEach((u, i) => units.put(i + 2, 1, { v: u }));
  const book: XBook = { title: "Staff roster", sheets: [s, units], names: [], date1904: false };
  return {
    book,
    shape: "regular",
    regions: {
      roster: {
        sheet: "Roster",
        range: `A1:I${last}`,
        title: [],
        header: { first: 1, last: 1 },
        data: { first: 2, last },
        totals: [],
        key: 1,
        source: "detected",
      },
      units: {
        sheet: "Units",
        range: `A1:A${UNITS.length + 1}`,
        title: [],
        header: { first: 1, last: 1 },
        data: { first: 2, last: UNITS.length + 1 },
        totals: [],
        key: 1,
        source: "detected",
      },
    },
    rows: {
      first: { sheet: "Roster", row: 2, label: names[0] ?? "" },
      last: { sheet: "Roster", row: last, label: names.at(-1) ?? "" },
    },
    cells: { "lookup.missing": "Roster!K2", "first.code": "Roster!A2" },
    codes: [`Roster!A2:A${last}`],
    departures: [],
  };
};
