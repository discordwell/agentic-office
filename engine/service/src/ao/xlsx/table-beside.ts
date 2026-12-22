// The columns a save types right beside a table of the workbook: a heading in the table's header row and cells under
// it, where the sheet held nothing. The table takes them in, as Excel's own takes in what is typed at its edge. A
// column apart from the table, one the sheet held already and one a line of format.md gives a table of its own stay out.
import { columnLetters, formatA1, parseA1, type Area } from "@agentic-office/types";
import type { SheetModel, WorkbookModel } from "../../core/sml/index.ts";
import type { SheetEdit } from "./edits.ts";
import { cellKey } from "./sheet.ts";

type Look = Extract<SheetEdit, { kind: "look" }>;
type SetCell = Extract<SheetEdit, { kind: "set" }>;
type Table = SheetModel["tables"][number];

const meets = (a: Area, b: Area): boolean =>
  a.top <= b.bottom && b.top <= a.bottom && a.left <= b.right && b.left <= a.right;
const areaOf = (at: string): Area | null => {
  const p = parseA1(at);
  return p.ok ? p.range : null;
};

/** The words a cell is typed with, a year's digits too; null for a formula, another value or nothing. */
function headingOf(e: SetCell | undefined): string | null {
  const v = e?.value;
  if (typeof v === "number") return String(v);
  const text = typeof v === "string" ? v : typeof v === "object" && v !== null && "text" in v ? v.text : "";
  return text.trim() === "" || text.startsWith("=") ? null : text.trim();
}

/** The cells the save fills of what the sheet has: each edit's area. */
function filled(edits: readonly SheetEdit[]): Area[] {
  return edits.flatMap((e) => {
    if (e.kind === "fill") return areaOf(e.range) ?? [];
    return e.kind === "set" && e.under === undefined && e.value !== null ? (areaOf(e.at) ?? []) : [];
  });
}

/** The table with each column typed beside it, as the look line that would grow it; null for none. */
function widened(sheet: SheetModel, t: Table, edits: readonly SheetEdit[], put: readonly Area[]): Look | null {
  const heads = new Map(edits.flatMap((e) => (e.kind === "set" && e.under === undefined ? [[e.at, e] as const] : [])));
  const names = new Set(t.columns.map((c) => c.name.toLowerCase()));
  const from: SetCell[] = [];
  for (let col = t.range.right + 1; ; col++) {
    const head = heads.get(cellKey(t.range.top, col));
    const name = headingOf(head)?.toLowerCase();
    const area = { top: t.range.top, bottom: t.range.bottom, left: col, right: col };
    const under = { ...area, top: t.range.top + 1 };
    const held = [...sheet.merges, ...sheet.tables.map((x) => x.range)].some((a) => meets(a, area));
    const empty = Array.from({ length: area.bottom - area.top + 1 }, (_, k) => sheet.cells.get(area.top + k, col)).every(
      (c) => c === undefined || (c.cached === null && c.formula === null),
    );
    if (head === undefined || name === undefined || names.has(name) || held || !empty || !put.some((a) => meets(a, under))) break;
    names.add(name);
    from.push(head);
  }
  const [first, last] = [from[0], from.at(-1)];
  if (first === undefined || last === undefined) return null;
  const right = t.range.right + from.length;
  const cols = [...new Set([t.range.right + 1, right])].map(columnLetters).join(" to ");
  return {
    kind: "look",
    sheet: sheet.name,
    target: { range: formatA1({ ...t.range, right }, null), table: { name: t.name } },
    from: { ...first.from, before: "", after: `the table ${t.name} takes in ${from.length === 1 ? "column" : "columns"} ${cols}, typed beside it` },
  };
}

/** The looks that grow each table by the columns the save's `edits` type beside it. */
export function tablesWidened(model: WorkbookModel, edits: readonly SheetEdit[]): Look[] {
  return model.sheets.flatMap((sheet) => {
    if (sheet.tables.length === 0) return [];
    const own = edits.filter((e) => e.kind !== "tab" && e.sheet === sheet.name);
    if (own.some((e) => (e.kind === "insert" || e.kind === "delete") && e.axis === "cols")) return [];
    const put = filled(own);
    const asked = own.flatMap((e) => (e.kind === "look" && e.target.table !== undefined ? (areaOf(e.target.range) ?? []) : []));
    return sheet.tables.flatMap((t) =>
      !t.header || t.query !== null || asked.some((a) => meets(a, t.range)) ? [] : (widened(sheet, t, own, put) ?? []),
    );
  });
}
