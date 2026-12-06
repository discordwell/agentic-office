// A file's seed comes from its id, so adding a file never moves another's bytes.
import type { SheetFamily, SheetFeature, SheetSpec } from "./fixture.ts";
import { seedOf } from "./random.ts";

export interface MatrixBook {
  readonly id: string;
  readonly spec: SheetSpec;
}

export const FAMILIES: readonly SheetFamily[] = [
  "budget_lines",
  "roster",
  "rates_form",
  "multi_sheet_model",
  "excel_table",
  "spills",
  "data_table",
  "irregular_model",
];

/** Rows per size, and for budget lines the departures planted at each size. */
const SIZES: Readonly<
  Record<SheetFamily, readonly (readonly [rows: number, departures: number])[]>
> = {
  budget_lines: [
    [12, 0],
    [40, 1],
    [120, 2],
    [207, 4],
  ],
  roster: [
    [8, 0],
    [25, 0],
    [60, 0],
    [150, 0],
  ],
  rates_form: [
    [3, 0],
    [5, 0],
    [8, 0],
    [12, 0],
  ],
  multi_sheet_model: [
    [5, 0],
    [5, 0],
    [5, 0],
    [5, 0],
  ],
  excel_table: [
    [6, 0],
    [20, 0],
    [50, 0],
    [120, 0],
  ],
  spills: [
    [6, 0],
    [12, 0],
    [30, 0],
    [60, 0],
  ],
  data_table: [
    [5, 0],
    [5, 0],
    [5, 0],
    [5, 0],
  ],
  irregular_model: [
    [3, 0],
    [4, 0],
    [6, 0],
    [8, 0],
  ],
};

const book = (id: string, family: SheetFamily, rows: number, departures: number): MatrixBook => ({
  id,
  spec: { seed: seedOf(id), family, rows, departures },
});

/** 32 books: each family at four sizes, `<family>.<1 to 4>`. */
export const XLSX_MATRIX: readonly MatrixBook[] = FAMILIES.flatMap((f) =>
  SIZES[f].map(([rows, departures], i) => book(`${f}.${i + 1}`, f, rows, departures)),
);

/** Budget lines at six sizes; the three largest pass one read window. */
export const XLSX_LADDER: readonly MatrixBook[] = [250, 500, 1000, 2000, 4000, 8000].map((n) =>
  book(`ladder.${n}`, "budget_lines", n, 0),
);

/** One book per family: `<family>.1`. */
export const XLSX_SAMPLES: readonly MatrixBook[] = FAMILIES.flatMap((f) =>
  XLSX_MATRIX.filter((b) => b.id === `${f}.1`),
);

export function findBook(id: string): MatrixBook | undefined {
  return [...XLSX_MATRIX, ...XLSX_LADDER].find((b) => b.id === id);
}

export const CONSTRUCT_MATRIX: readonly {
  readonly construct: string;
  readonly family: SheetFamily;
  readonly features: readonly SheetFeature[];
}[] = [
  { construct: "a plain range", family: "budget_lines", features: ["formulas", "cells.number"] },
  {
    construct: "an Excel table",
    family: "excel_table",
    features: ["tables", "tables.totals", "tables.calculated"],
  },
  { construct: "shared formulas", family: "budget_lines", features: ["formulas.shared_groups"] },
  { construct: "a spill", family: "spills", features: ["formulas.spill"] },
  { construct: "a legacy array", family: "spills", features: ["formulas.array"] },
  { construct: "a data table", family: "data_table", features: ["formulas.data_table"] },
  { construct: "merges", family: "budget_lines", features: ["merges"] },
  { construct: "conditional formats", family: "budget_lines", features: ["conditional"] },
  { construct: "validation", family: "roster", features: ["validation"] },
  { construct: "x14 rules", family: "roster", features: ["validation.x14"] },
  {
    construct: "x14 conditional formats",
    family: "multi_sheet_model",
    features: ["conditional.x14"],
  },
  { construct: "notes", family: "budget_lines", features: ["notes"] },
  { construct: "a chart", family: "multi_sheet_model", features: ["charts"] },
  { construct: "a defined name", family: "multi_sheet_model", features: ["names", "names.local"] },
  {
    construct: "a second sheet's references",
    family: "budget_lines",
    features: ["formulas.cross_sheet"],
  },
];
