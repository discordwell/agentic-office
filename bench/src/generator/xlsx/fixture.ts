// What a generated workbook declares beside itself (fixture.json): its spec, a count for every feature it carries,
// its regions with their header, data and total rows, named rows and cells, code cells and the departures it
// plants. A check compares with the declaration, never with counts taken from the file.

export type SheetFamily =
  | "budget_lines"
  | "roster"
  | "rates_form"
  | "multi_sheet_model"
  | "excel_table"
  | "spills"
  | "data_table"
  | "irregular_model";

export interface SheetSpec {
  readonly seed: number;
  readonly family: SheetFamily;
  /** Data rows of the family's main region. */
  readonly rows: number;
  /** Departures planted in the main region, 0 to 4. */
  readonly departures: number;
}

/** Features a generated file declares, each read back by the bench's reader (read-features.ts). */
export const SHEET_FEATURES = [
  "sheets",
  "sheets.hidden",
  "sheets.very_hidden",
  "cells.number",
  "cells.text",
  "cells.inline",
  "cells.bool",
  "cells.date",
  "cells.code",
  "cells.rich",
  "values.error",
  "formulas",
  "formulas.shared_groups",
  "formulas.array",
  "formulas.spill",
  "formulas.data_table",
  "formulas.cross_sheet",
  "names",
  "names.local",
  "merges",
  "conditional",
  "conditional.x14",
  "validation",
  "validation.x14",
  "hyperlinks",
  "autofilter",
  "tables",
  "tables.totals",
  "tables.calculated",
  "notes",
  "charts",
  "rows.hidden",
  "cols.hidden",
  "panes.frozen",
] as const;
export type SheetFeature = (typeof SHEET_FEATURES)[number];

export interface LineSpan {
  readonly first: number;
  readonly last: number;
}

/** A region as a person sees it; a hand label of a real workbook's region takes the same shape. */
export interface RegionLabel {
  readonly sheet: string;
  /** Its cells, title rows above it left out: "A4:F212". */
  readonly range: string;
  /** Title and caption cells above or beside it. */
  readonly title: readonly string[];
  readonly header: LineSpan | null;
  readonly data: LineSpan;
  /** Rows after the data whose cells aggregate it, or that a label names a total. */
  readonly totals: readonly number[];
  /** The column whose text names each data row, or null. */
  readonly key: number | null;
  readonly source: "excel_table" | "detected" | "form";
}

export type DepartureKind =
  | "typed_in_formula_column"
  | "empty_in_formula_column"
  | "formula_differs"
  | "total_partial";

export interface SheetFixture {
  readonly spec: SheetSpec;
  readonly shape: "regular" | "irregular";
  readonly counts: Readonly<Partial<Record<SheetFeature, number>>>;
  readonly regions: Readonly<Record<string, RegionLabel>>;
  /** A data row a task may name, by its label: "Lines!6". */
  readonly rows: Readonly<
    Record<string, { readonly sheet: string; readonly row: number; readonly label: string }>
  >;
  /** A cell a task may name: "Lines!D6". */
  readonly cells: Readonly<Record<string, string>>;
  /** Ranges of text cells that hold codes with leading zeros. */
  readonly codes: readonly string[];
  readonly departures: readonly { readonly kind: DepartureKind; readonly at: string }[];
}
