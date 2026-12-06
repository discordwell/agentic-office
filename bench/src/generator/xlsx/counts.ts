// The declared side of the feature counts: each feature counted from the generator's own model, before any byte is
// written. read-features.ts counts the same features from the file with the bench's reader, and the two must agree.
import type { XBook, XCell, XSheet } from "./book.ts";
import type { SheetFeature } from "./fixture.ts";
import { formatCode } from "./styles.ts";

type Counts = Partial<Record<SheetFeature, number>>;

const cellsOf = (s: XSheet): XCell[] => [...s.cells.values()].flatMap((line) => [...line.values()]);
const isFormula = (c: XCell): boolean =>
  c.member !== true && (c.f !== undefined || c.store !== undefined);

function cellCounts(c: XCell, add: (f: SheetFeature, n?: number) => void): void {
  if (c.runs !== undefined) {
    add("cells.text");
    add("cells.rich");
    return;
  }
  if (isFormula(c)) {
    add("formulas");
    const st = c.store;
    if (typeof c.v === "object") add("values.error");
    if (st?.kind === "array") add(st.dynamic ? "formulas.spill" : "formulas.array");
    if (st?.kind === "dataTable") add("formulas.data_table");
    if ((c.f ?? "").includes("!")) add("formulas.cross_sheet");
    return;
  }
  if (c.member === true) return;
  if (typeof c.v === "string") {
    add("cells.text");
    if (c.inline === true) add("cells.inline");
    if (/^0\d+$/.test(c.v)) add("cells.code");
  } else if (typeof c.v === "number") {
    add("cells.number");
    const code =
      c.s === undefined
        ? "General"
        : typeof c.s === "string"
          ? formatCode(c.s)
          : (c.s.numFmt ?? "General");
    if (/[dy]/.test(code) && code !== "General") add("cells.date");
  } else if (typeof c.v === "boolean") add("cells.bool");
}

function sheetCounts(s: XSheet, add: (f: SheetFeature, n?: number) => void): void {
  const cells = cellsOf(s);
  for (const c of cells) cellCounts(c, add);
  const groups = new Set(cells.flatMap((c) => (c.store?.kind === "shared" ? [c.store.si] : [])));
  add("formulas.shared_groups", groups.size);
  if (s.state === "hidden") add("sheets.hidden");
  if (s.state === "veryHidden") add("sheets.very_hidden");
  add("merges", s.merges.length);
  add("conditional", s.conditional.length);
  add("conditional.x14", s.x14Conditional.length);
  add("validation", s.validations.length);
  add("validation.x14", s.x14Validations.length);
  add("hyperlinks", s.hyperlinks.length);
  if (s.autoFilter !== null) add("autofilter");
  add("tables", s.tables.length);
  add("tables.totals", s.tables.filter((t) => t.totals).length);
  add(
    "tables.calculated",
    s.tables.reduce((n, t) => n + t.columns.filter((c) => c.calculated !== undefined).length, 0),
  );
  add("notes", s.notes.length);
  if (s.chart !== null) add("charts");
  add("rows.hidden", s.hiddenRows.size);
  add(
    "cols.hidden",
    s.cols.filter((c) => c.hidden === true).reduce((n, c) => n + c.max - c.min + 1, 0),
  );
  if (s.freeze !== null) add("panes.frozen");
}

/** Every feature the book carries at least once, with its count. */
export function countFeatures(book: XBook): Counts {
  const out: Counts = {};
  const add = (f: SheetFeature, n = 1): void => {
    if (n > 0) out[f] = (out[f] ?? 0) + n;
  };
  add("sheets", book.sheets.length);
  for (const s of book.sheets) sheetCounts(s, add);
  add("names", book.names.filter((n) => n.local === undefined).length);
  add("names.local", book.names.filter((n) => n.local !== undefined).length);
  return out;
}
