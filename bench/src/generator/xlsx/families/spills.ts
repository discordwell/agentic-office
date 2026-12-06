// Spills and legacy arrays: a Data sheet and a Report whose SORT, UNIQUE and SEQUENCE anchors carry cm="1" and a ref
// over their spill, with each member's value stored and xl/metadata.xml's dynamic-array record; and two legacy
// arrays, one cell and four cells. Part codes are zero-padded, so a plain sort is Excel's sort.
import { cellName } from "../a1.ts";
import { XSheet, type Scalar, type XBook } from "../book.ts";
import { draw, REGIONS } from "../random.ts";
import type { Family } from "./family.ts";

/** A dynamic array at (row, col) over `values`, down one column. */
function spill(s: XSheet, row: number, col: number, f: string, values: readonly Scalar[]): void {
  const end = cellName(row + values.length - 1, col);
  const ref = values.length === 1 ? end : `${cellName(row, col)}:${end}`;
  values.forEach((v, i) =>
    s.put(
      row + i,
      col,
      i === 0 ? { f, v, store: { kind: "array", ref, dynamic: true } } : { v, member: true },
    ),
  );
}

export const spills: Family = (spec) => {
  const d = draw(spec.seed);
  const n = Math.max(6, spec.rows);
  const last = n + 1;
  const data = new XSheet("Data");
  data.line(
    1,
    1,
    ["Part", "Team", "Score"].map((v) => ({ v, s: "header" as const })),
  );
  const parts = d
    .shuffle([...Array(900).keys()])
    .slice(0, n)
    .map((k) => `Part ${String(k + 100).padStart(3, "0")}`);
  const teams: string[] = [];
  const scores: number[] = [];
  parts.forEach((p, i) => {
    const team = d.pick(REGIONS);
    const score = d.int(10, 99);
    teams.push(team);
    scores.push(score);
    data.line(i + 2, 1, [{ v: p }, { v: team }, { v: score, s: "integer" }]);
  });
  const r = new XSheet("Report");
  r.line(1, 1, [
    { v: "Sorted parts", s: "header" },
    null,
    { v: "Teams", s: "header" },
    null,
    { v: "Index", s: "header" },
    null,
    { v: "Total score", s: "header" },
    null,
    { v: "Doubled", s: "header" },
  ]);
  spill(r, 2, 1, `_xlfn._xlws.SORT(Data!A2:A${last})`, [...parts].sort());
  spill(r, 2, 3, `_xlfn.UNIQUE(Data!B2:B${last})`, [...new Set(teams)]);
  spill(r, 2, 5, "_xlfn.SEQUENCE(5)", [1, 2, 3, 4, 5]);
  r.put(2, 7, {
    f: `SUM(Data!C2:C${last}*1)`,
    v: scores.reduce((a, b) => a + b, 0),
    store: { kind: "array", ref: "G2", dynamic: false },
  });
  scores
    .slice(0, 4)
    .forEach((sc, i) =>
      r.put(
        2 + i,
        9,
        i === 0
          ? { f: "Data!C2:C5*2", v: sc * 2, store: { kind: "array", ref: "I2:I5", dynamic: false } }
          : { v: sc * 2, member: true },
      ),
    );
  const book: XBook = { title: "Parts report", sheets: [data, r], names: [], date1904: false };
  return {
    book,
    shape: "regular",
    regions: {
      data: {
        sheet: "Data",
        range: `A1:C${last}`,
        title: [],
        header: { first: 1, last: 1 },
        data: { first: 2, last },
        totals: [],
        key: 1,
        source: "detected",
      },
    },
    rows: { first: { sheet: "Data", row: 2, label: parts[0] ?? "" } },
    cells: {
      "report.sorted": "Report!A2",
      "report.teams": "Report!C2",
      "report.total": "Report!G2",
      "report.doubled": "Report!I2",
    },
    codes: [],
    departures: [],
  };
};
