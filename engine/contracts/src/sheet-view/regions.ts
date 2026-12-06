// X-A's region lines: the region line, one line per column with its role, class, facts and departures, each
// rule under its column, and the total line. A later window of a region prints one compact line in their place,
// with the call that prints the profiles.
import type { CallRenderer } from "@agentic-office/tools";
import type {
  ColumnLine,
  RegionView,
  RowWindow,
  SheetReadInput,
  ShownCell,
} from "../sheet/index.ts";
import { capped } from "./header.ts";

export interface RegionWords {
  readonly classes: boolean;
  /** The cells the result holds, for a column's number format when no class is named (arm wb-noclass). */
  readonly cells: readonly ShownCell[];
}

function columnLabel(c: ColumnLine): string {
  return c.header === null ? c.col : `${c.col} "${c.header}"`;
}

function roleText(c: ColumnLine): string {
  if (c.role === "label") return c.key ? "label, key" : "label";
  if (c.role === "input") return `input · ${c.type}`;
  // A formula column with no one pattern, a formula per row, prints no formula.
  if (c.formula === null) return "formula, per row";
  const fills = c.fills === null ? "" : ` in ${c.fills}`;
  return `formula ${c.formula}${fills}`;
}

/** The number format most of the column's cells in this result carry, for arm wb-noclass. */
function columnFormat(col: string, r: RegionView, cells: readonly ShownCell[]): string | null {
  const tally = new Map<string, number>();
  for (const c of cells) {
    const m = /^([A-Z]+)(\d+)$/u.exec(c.at);
    const row = Number(m?.[2] ?? "0");
    if (m?.[1] !== col || row < r.data.first || row > r.data.last) continue;
    tally.set(c.numberFormat, (tally.get(c.numberFormat) ?? 0) + 1);
  }
  let best: string | null = null;
  let most = 0;
  for (const [f, n] of tally)
    if (n > most) {
      best = f;
      most = n;
    }
  return best;
}

function classText(c: ColumnLine, r: RegionView, w: RegionWords): string[] {
  if (w.classes) return c.style === null ? [] : [c.style];
  const format = columnFormat(c.col, r, w.cells);
  return format === null ? [] : [format];
}

function columnText(c: ColumnLine, r: RegionView, w: RegionWords): string {
  const parts = [roleText(c), ...classText(c, r, w), ...c.facts];
  if (w.classes && c.departures.length > 0) parts.push(`departs: ${capped(c.departures, "; ")}`);
  return parts.join(" · ");
}

function totalText(r: RegionView, w: RegionWords): string {
  const t = r.totals;
  if (t === null) return "";
  const cells = t.cells.map((c) =>
    c.formula !== null
      ? `${c.col} ${c.formula} ${c.shown}`
      : c.text !== null
        ? `${c.col} "${c.text}"`
        : `${c.col} ${c.shown}`,
  );
  if (w.classes && t.style !== null) cells.push(t.style);
  return cells.join(" · ");
}

/** The header cells' class: the one most hold, then each cell that holds another: " in S1, F4 in S9". */
function headerClass(r: RegionView, w: RegionWords): string {
  if (!w.classes || r.header === null) return "";
  const cells = (r.columns ?? []).flatMap((c) =>
    c.headerStyle === null ? [] : [{ col: c.col, style: c.headerStyle }],
  );
  const tally = new Map<string, number>();
  for (const c of cells) tally.set(c.style, (tally.get(c.style) ?? 0) + 1);
  const most = [...tally].sort((a, b) => b[1] - a[1])[0]?.[0];
  if (most === undefined) return "";
  const others = cells
    .filter((c) => c.style !== most)
    .map((c) => `${c.col}${r.header} in ${c.style}`);
  return ` in ${[most, ...others].join(", ")}`;
}

function regionLine(r: RegionView, window: RowWindow | null, w: RegionWords): string {
  const parts = [r.table === null ? `region ${r.range}` : `table "${r.table}" ${r.range}`];
  parts.push(r.header === null ? "no header row" : `header row ${r.header}${headerClass(r, w)}`);
  const rows = r.data.last - r.data.first + 1;
  const all = window !== null && window.first <= r.data.first && window.last >= r.data.last;
  const from =
    r.data.first === r.data.last
      ? `data row ${r.data.first}`
      : `data rows ${r.data.first} to ${r.data.last}`;
  parts.push(all ? from : `${from} (${rows})`);
  if (r.total !== null) parts.push(`total row ${r.total}`);
  return parts.join(" · ");
}

/** The region line, its column lines and its total line, indented under the sheet. */
export function regionLines(r: RegionView, window: RowWindow | null, w: RegionWords): string[] {
  const columns = r.columns ?? [];
  const total = r.totals === null ? [] : [`total row ${r.totals.row}`];
  const width =
    Math.max(0, ...columns.map((c) => columnLabel(c).length), ...total.map((t) => t.length)) + 2;
  const out = [`  ${regionLine(r, window, w)}`];
  for (const c of columns) {
    out.push(`    ${columnLabel(c).padEnd(width)}${columnText(c, r, w)}`);
    for (const rule of c.rules) out.push(`    ${"".padEnd(width)}highlight: ${rule}`);
  }
  if (r.totals !== null) out.push(`    ${(total[0] ?? "").padEnd(width)}${totalText(r, w)}`);
  return out;
}

/** A later window's line for a region: its formulas and classes, and the call that prints its profiles. */
export function compactRegionLine(
  r: RegionView,
  sheet: string,
  w: RegionWords,
  render: CallRenderer,
): string {
  const columns = r.columns ?? [];
  const formulas = columns.flatMap((c) =>
    c.role === "formula" && c.formula !== null ? [`${c.col} ${c.formula}`] : [],
  );
  const classes = columns.flatMap((c) => classText(c, r, w).map((s) => `${c.col} ${s}`));
  const named =
    classes.length === 0 ? [] : [`${w.classes ? "classes" : "formats"} ${classes.join(", ")}`];
  const input: SheetReadInput = { sheet };
  const head = r.table === null ? `region ${r.range}` : `table "${r.table}" ${r.range}`;
  return [head, ...formulas, ...named, `profiles: ${render.call("sheet.read", { ...input })}`].join(
    " · ",
  );
}

/** Whether a region prints its profiles: its first window, or no window on it. */
export function printsProfiles(r: RegionView, window: RowWindow | null): boolean {
  if (r.columns === null) return false;
  if (window === null || window.last < r.data.first || window.first > r.data.last) return true;
  return window.first <= r.data.first;
}
