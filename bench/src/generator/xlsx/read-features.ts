// The read side of the feature counts: each feature of SHEET_FEATURES counted from the file by the bench's reader. A
// member of an array or data table range stores a value with no formula, so it counts as neither a formula nor a
// constant, as the generator's model counts it.
import { expandFormulas } from "../../xlsx/formula/index.ts";
import type { Cell, SheetRead, Workbook } from "../../xlsx/reader/index.ts";
import type { SheetFeature } from "./fixture.ts";

type Counts = Partial<Record<SheetFeature, number>>;
type Add = (f: SheetFeature, n?: number) => void;

function constantCounts(c: Cell, wb: Workbook, add: Add): void {
  const v = c.value;
  if (v === null) return;
  if (v.kind === "text") {
    add("cells.text");
    if (c.type === "inlineStr") add("cells.inline");
    if (v.value.runs !== null) add("cells.rich");
    if (/^0\d+$/.test(v.value.text)) add("cells.code");
  } else if (v.kind === "number") {
    add("cells.number");
    const code = wb.xfFormats[c.xf] ?? "General";
    if (code !== "General" && /[dy]/.test(code)) add("cells.date");
  } else if (v.kind === "bool") add("cells.bool");
}

function formulaCounts(c: Cell, add: Add): void {
  const f = c.formula;
  if (f === null) return;
  add("formulas");
  if (c.value?.kind === "error") add("values.error");
  if (f.kind === "array") add(c.cm === null ? "formulas.array" : "formulas.spill");
  if (f.kind === "dataTable") add("formulas.data_table");
  if (f.text.includes("!")) add("formulas.cross_sheet");
}

function sheetCounts(s: SheetRead, wb: Workbook, add: Add): void {
  const members = new Set(
    [...expandFormulas(s).entries()].filter(([, f]) => f.anchor !== null).map(([k]) => k),
  );
  for (const c of s.cells) {
    if (c.formula !== null) formulaCounts(c, add);
    else if (!members.has(`${c.row},${c.col}`)) constantCounts(c, wb, add);
  }
  const groups = new Set(
    s.cells.flatMap((c) => (c.formula?.kind === "shared" ? [c.formula.si] : [])),
  );
  add("formulas.shared_groups", groups.size);
  if (s.state === "hidden") add("sheets.hidden");
  if (s.state === "veryHidden") add("sheets.very_hidden");
  add("merges", s.merges.length);
  const rules = (kind: "conditional" | "validation", ext: boolean): number =>
    s.rules.filter((r) => r.kind === kind && r.ext === ext).length;
  add("conditional", rules("conditional", false));
  add("conditional.x14", rules("conditional", true));
  add("validation", rules("validation", false));
  add("validation.x14", rules("validation", true));
  add("hyperlinks", s.hyperlinks.length);
  if (s.autoFilter !== null) add("autofilter");
  add("tables", s.tables.length);
  add("tables.totals", s.tables.filter((t) => t.totalsRows > 0).length);
  add(
    "tables.calculated",
    s.tables.reduce((n, t) => n + t.columns.filter((c) => c.calculated !== null).length, 0),
  );
  add("notes", s.notes.length);
  add("charts", s.drawings.filter((d) => d.chart !== null).length);
  add("rows.hidden", s.rows.filter((r) => r.hidden).length);
  add(
    "cols.hidden",
    s.cols.filter((c) => c.hidden).reduce((n, c) => n + c.max - c.min + 1, 0),
  );
  if (s.view?.pane?.state === "frozen") add("panes.frozen");
}

/** Every feature the workbook carries at least once, with its count. */
export function readFeatures(wb: Workbook): Counts {
  const out: Counts = {};
  const add: Add = (f, n = 1) => {
    if (n > 0) out[f] = (out[f] ?? 0) + n;
  };
  add("sheets", wb.sheets.length);
  for (const s of wb.sheets) sheetCounts(s, wb, add);
  add("names", wb.names.filter((n) => n.scope === null).length);
  add("names.local", wb.names.filter((n) => n.scope !== null).length);
  return out;
}
