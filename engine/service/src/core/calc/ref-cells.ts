// The cells a structured reference names, and the sheets a formula names by their names.
import type { CellAt, RangeAt } from "@agentic-office/types";
import type { SheetNames, StructuredRef } from "../formula/index.ts";
import type { TableModel, WorkbookModel } from "../sml/index.ts";

export function sheetNamesOf(model: WorkbookModel): SheetNames {
  const keys = new Map(model.sheets.map((s) => [s.name.toLowerCase(), s.key] as const));
  return { key: (name) => keys.get(name.toLowerCase()) ?? null };
}

export function inside(r: RangeAt, at: CellAt): boolean {
  return (
    r.sheet === at.sheet &&
    at.row >= r.top &&
    at.row <= r.bottom &&
    at.col >= r.left &&
    at.col <= r.right
  );
}

/** The table a structured reference is of; one that names none is of the table its formula stands in. */
export function tableAt(model: WorkbookModel, ref: StructuredRef, at: CellAt): TableModel | undefined {
  const tables = model.sheets.flatMap((s) => s.tables);
  if (ref.table === null) return tables.find((t) => inside(t.range, at));
  const name = ref.table.toLowerCase();
  return tables.find((t) => t.name.toLowerCase() === name);
}

/** The cells a structured reference reads, or null when no table of its name exists. */
export function tableCells(model: WorkbookModel, ref: StructuredRef, at: CellAt): RangeAt[] | null {
  const t = tableAt(model, ref, at);
  if (t === undefined) return null;
  const r = t.range;
  const dataTop = r.top + (t.header ? 1 : 0);
  const dataBottom = r.bottom - (t.totals ? 1 : 0);
  const rows: Record<StructuredRef["item"], readonly [number, number]> = {
    data: [dataTop, dataBottom],
    headers: [r.top, r.top],
    totals: [r.bottom, r.bottom],
    all: [r.top, r.bottom],
    this_row: [at.row, at.row],
    headers_data: [r.top, dataBottom],
    data_totals: [dataTop, r.bottom],
  };
  const index = (name: string | null): number =>
    name === null ? -1 : t.columns.findIndex((c) => c.name.toLowerCase() === name.toLowerCase());
  const first = index(ref.column);
  const last = ref.toColumn === null ? first : index(ref.toColumn);
  if (ref.column !== null && (first < 0 || last < 0)) return null;
  const [top, bottom] = rows[ref.item];
  return [
    {
      sheet: r.sheet,
      top,
      bottom,
      left: ref.column === null ? r.left : r.left + Math.min(first, last),
      right: ref.column === null ? r.right : r.left + Math.max(first, last),
    },
  ];
}

