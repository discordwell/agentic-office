// regionsOf: a sheet's regions, derived from the model on each read and never stored in the file. Its Excel tables,
// the regions the scan finds, then the forms among the cells left over, each with its profiles. A draft's model never
// changes, so the answer is kept for it.
import type { CellAt, RangeAt } from "@agentic-office/types";
import { formatA1 } from "@agentic-office/types";
import type { CellModel, ColumnProfile, Region, RegionId, SheetModel, WorkbookModel } from "../sml/model.ts";
import { rowsBetween, sameCell, type SheetNow } from "./again.ts";
import { DETECTION, type RegionShape, type Scope } from "./detect.ts";
import { typedAlike } from "./label-rows.ts";
import { formShapes } from "./forms.ts";
import { isFilled, textOf } from "./grid.ts";
import { gridOf } from "./grid-rows.ts";
import { profileOf, validationOf, type ProfileContext } from "./profile.ts";
import { regionShapes, scopeOf } from "./scan.ts";
import { shownText } from "./shown.ts";

const TITLE_ROWS = 3;

function rangeOf(sheet: SheetModel, s: RegionShape): RangeAt {
  return {
    sheet: sheet.key,
    top: s.header?.first ?? s.data.first,
    left: s.left,
    bottom: s.totals?.last ?? s.data.last,
    right: s.right,
  };
}

/** A column's header: each header row's text, or a merge's over it, joined; a table's column name. */
function headerText(
  sheet: SheetModel,
  model: WorkbookModel,
  s: RegionShape,
  col: number,
): string | null {
  if (s.table !== null) return s.table.columns[col - s.left]?.name ?? null;
  if (s.header === null) return null;
  const parts: string[] = [];
  for (let r = s.header.first; r <= s.header.last; r++) {
    const m = sheet.merges.find(
      (x) => r >= x.top && r <= x.bottom && col >= x.left && col <= x.right,
    );
    const c = m === undefined ? sheet.cells.get(r, col) : sheet.cells.get(m.top, m.left);
    if (!isFilled(c)) continue;
    const t = shownText(c, model).shown.trim();
    if (t !== "" && parts.at(-1) !== t) parts.push(t);
  }
  return parts.length === 0 ? null : parts.join(" ");
}

/** Data rows whose only filled cell in the region is one text, section headings; and the other rows that hold
 * something in it. */
function rowKinds(
  sheet: SheetModel,
  s: RegionShape,
): { sections: Set<number>; entries: Set<number> } {
  const sections = new Set<number>();
  const entries = new Set<number>();
  for (let r = s.data.first; r <= s.data.last; r++) {
    const cells = sheet.cells
      .row(r)
      .filter((c) => isFilled(c) && c.at.col >= s.left && c.at.col <= s.right);
    if (cells.length === 1 && textOf(cells[0]) !== null) sections.add(r);
    else if (cells.length > 0) entries.add(r);
  }
  return { sections, entries };
}

/** The first text column whose data values are all distinct. */
function keyColumn(
  columns: readonly ColumnProfile[],
  sheet: SheetModel,
  s: RegionShape,
  sections: ReadonlySet<number>,
): number | null {
  for (const p of columns) {
    const seen = new Set<string>();
    let all = true;
    for (let r = s.data.first; r <= s.data.last && all; r++) {
      const c = sheet.cells.get(r, p.col);
      if (!isFilled(c) || (sections.has(r) && p.col !== s.left)) continue;
      const t = textOf(c);
      if (t === null || seen.has(t)) all = false;
      else seen.add(t);
    }
    if (all && seen.size > 0) return p.col;
  }
  return null;
}

/** The key column, or the first two text columns whose pairs are distinct ("Storm · Culvert repair"). */
function labelColumns(
  columns: readonly ColumnProfile[],
  key: number | null,
  sheet: SheetModel,
  s: RegionShape,
): number[] {
  if (key !== null) return [key];
  const texts = columns.filter((p) => p.type === "text").map((p) => p.col);
  const [a, b] = texts;
  if (a === undefined) return [];
  if (b === undefined) return [a];
  const seen = new Set<string>();
  for (let r = s.data.first; r <= s.data.last; r++) {
    const pair = `${textOf(sheet.cells.get(r, a)) ?? ""}\u0000${textOf(sheet.cells.get(r, b)) ?? ""}`;
    if (seen.has(pair)) return [a];
    seen.add(pair);
  }
  return [a, b];
}

function titleCells(sheet: SheetModel, range: RangeAt): CellAt[] {
  const out: CellAt[] = [];
  for (let r = Math.max(1, range.top - TITLE_ROWS); r < range.top; r++)
    for (const c of sheet.cells.row(r))
      if (isFilled(c) && c.at.col >= range.left && c.at.col <= range.right) out.push(c.at);
  return out;
}

/** At least half the data rows hold a run of three formulas of one relative form across. */
function runsAcross(sheet: SheetModel, s: RegionShape): boolean {
  let rows = 0;
  for (let r = s.data.first; r <= s.data.last; r++) {
    let run = 1;
    let best = 0;
    for (let col = s.left + 1; col <= s.right; col++) {
      const here = sheet.cells.get(r, col)?.formula?.relative;
      run =
        here !== undefined && here === sheet.cells.get(r, col - 1)?.formula?.relative ? run + 1 : 1;
      best = Math.max(best, here === undefined ? 0 : run);
    }
    if (best >= 3) rows++;
  }
  return rows >= 2 && rows * 2 >= s.data.last - s.data.first + 1;
}

/** A region with what its columns were profiled from, for the next draft of its sheet. */
interface Told {
  readonly region: Region;
  readonly ctx: Omit<ProfileContext, "sheet" | "styles">;
}

/** What the changed `cols` of a region told before leave of it, the regions lying as they lay (again.ts). */
function toldAgain({ region, ctx: was }: Told, sheet: SheetModel, model: WorkbookModel, cols: ReadonlySet<number>): Told {
  const { shape } = was;
  const ctx = { ...was, sheet, styles: model.styles };
  const columns = region.columns.map((p) =>
    cols.has(p.col)
      ? profileOf(ctx, p.col, headerText(sheet, model, shape, p.col))
      : { ...p, header: headerText(sheet, model, shape, p.col), validation: validationOf(sheet, p.col, shape.data.first, shape.data.last) },
  );
  const texts = columns.some((p, k) => p.type !== region.columns[k]?.type) || columns.some((p) => cols.has(p.col) && p.type === "text");
  const key = texts || cols.has(region.keyColumn ?? 0) ? keyColumn(columns, sheet, shape, was.sections) : region.keyColumn;
  const labels = texts || key !== region.keyColumn ? labelColumns(columns, key, sheet, shape) : region.labelColumns;
  return { region: { ...region, columns, keyColumn: key, labelColumns: labels }, ctx: was };
}

function regionOf(sheet: SheetModel, model: WorkbookModel, s: RegionShape, scope: Scope): Told {
  const range = rangeOf(sheet, s);
  const { sections, entries } = rowKinds(sheet, s);
  const told = { shape: s, sections, entries, across: runsAcross(sheet, s) };
  const ctx: ProfileContext = { ...told, sheet, styles: model.styles };
  const columns: ColumnProfile[] = [];
  for (let col = s.left; col <= s.right; col++)
    columns.push(profileOf(ctx, col, headerText(sheet, model, s, col)));
  const key = keyColumn(columns, sheet, s, sections);
  const rows = s.data.last - s.data.first + 1;
  const dataRows: number[] = [];
  for (let r = s.data.first; r <= s.data.last; r++) dataRows.push(r);
  const alike = s.source === "excel_table" || typedAlike(scope, s.header, dataRows, s);
  const region: Region = {
    id: (s.table?.name ?? formatA1(range, sheet.name)) as RegionId,
    sheet: sheet.key,
    range,
    source: s.source,
    confidence: rows >= DETECTION.highRows && alike ? "high" : "low",
    title: titleCells(sheet, range),
    headerRow: s.header?.last ?? null,
    data: s.data,
    totalRow: s.totals?.first ?? null,
    keyColumn: key,
    labelColumns: labelColumns(columns, key, sheet, s),
    columns,
  };
  return { region, ctx: told };
}

// Kept per workbook, then sheet: a profile names classes of the workbook's style table, so a sheet the next draft
// carries over unchanged under a new table is derived again.
const cache = new WeakMap<WorkbookModel, WeakMap<SheetModel, readonly Region[]>>();

interface Last extends SheetNow {
  readonly told: readonly Told[];
}
/** The regions told last of a sheet's drafts, by the cells of its first row, which a draft shares with the one before. */
const LAST = new WeakMap<readonly CellModel[], Last>();

/** The sheet's regions: tables and detected regions top to bottom, then forms. */
export function regionsOf(sheet: SheetModel, model: WorkbookModel): readonly Region[] {
  const book = cache.get(model) ?? new WeakMap<SheetModel, readonly Region[]>();
  cache.set(model, book);
  const hit = book.get(sheet);
  if (hit !== undefined) return hit;
  const first = sheet.cells.row(sheet.cells.rowNumbers()[0] ?? 0);
  const last = LAST.get(first);
  const now = { sheet, styles: model.styles };
  const between = last === undefined ? null : rowsBetween(last, now);
  const told = last === undefined || between === null ? toldAnew(sheet, model) : toldFrom(last, sheet, model, between);
  LAST.set(first, { ...now, told });
  const regions = told.map((t) => t.region);
  book.set(sheet, regions);
  return regions;
}

/** The regions of the draft before with what the changed `rows` make of them. */
function toldFrom(last: Last, sheet: SheetModel, model: WorkbookModel, rows: readonly number[]): readonly Told[] {
  return last.told.map((t) => {
    const cols = new Set<number>();
    for (const r of rows) {
      const { range } = t.region;
      if (r < range.top || r > range.bottom) continue;
      const was = last.sheet.cells.row(r);
      for (const [k, c] of sheet.cells.row(r).entries()) if (!sameCell(c, was[k])) cols.add(c.at.col);
    }
    return toldAgain(t, sheet, model, cols);
  });
}

function toldAnew(sheet: SheetModel, model: WorkbookModel): readonly Told[] {
  const g = gridOf(sheet, model.styles);
  const shapes =
    sheet.kind === "worksheet" || sheet.kind === "macrosheet" ? regionShapes(g, sheet.tables) : [];
  const forms = formShapes(scopeOf(g, shapes));
  const all = scopeOf(g, []);
  return [...shapes, ...forms].map((s) => regionOf(sheet, model, s, all));
}

/** Whether a pivot table counts exactly the region's rows, headings and all: whoever drew it says it is a list. */
export const isCounted = (model: WorkbookModel, r: Region): boolean =>
  model.kept.some((k) => k.kind === "pivot_cache" && k.reads.some((a) => a.sheet === r.sheet && a.range.top === (r.headerRow ?? r.data.first) && a.range.bottom === r.data.last && a.range.left >= r.range.left && a.range.right <= r.range.right));
