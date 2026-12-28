// regionsOf: a sheet's regions, derived from the model on each read and never stored in the file. Its Excel tables,
// the regions the scan finds, then the forms among the cells left over, each with its profiles, which are made as they
// are asked for. A sheet never changes, so the answer is kept for it.
import type { CellAt, RangeAt } from "@agentic-office/types";
import { formatA1 } from "@agentic-office/types";
import type { ColumnProfile, Region, RegionId, SheetModel, StyleTable, WorkbookModel } from "../sml/model.ts";
import { once } from "../sml/once.ts";
import { eachPart } from "../sml/store.ts";
import { later } from "../later.ts";
import { foundBefore, type Found } from "./alike.ts";
import { DETECTION, type RegionShape, type Scope } from "./detect.ts";
import { typedAlike } from "./label-rows.ts";
import { formShapes } from "./forms.ts";
import { isFilled, textOf } from "./grid.ts";
import { gridOf } from "./grid-rows.ts";
import { profileOf, type ProfileContext } from "./profile.ts";
import { regionShapes, scopeOf } from "./scan.ts";
import { hasWords, isSeen, seenIn } from "./seen.ts";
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
  styles: StyleTable,
  s: RegionShape,
): { sections: Set<number>; entries: Set<number> } {
  const sections = new Set<number>();
  const entries = new Set<number>();
  const kinds = eachPart(sheet.cells, `rows ${s.left}:${s.right}`, [styles], (p) => {
    const own = { sections: [] as number[], entries: [] as number[] };
    const { rows, first, cols, codes } = seenIn(p, styles);
    for (let k = 0; k < rows.length; k++) {
      let [count, words] = [0, 0];
      for (let n = first[k] ?? 0; n < (first[k + 1] ?? 0); n++) {
        const col = cols[n] ?? 0;
        if (col < s.left || col > s.right || !isSeen(codes[n] ?? 0)) continue;
        count++;
        if (hasWords(codes[n] ?? 0)) words++;
      }
      if (count === 1 && words === 1) own.sections.push(rows[k] ?? 0);
      else if (count > 0) own.entries.push(rows[k] ?? 0);
    }
    return own;
  });
  const within = (r: number): boolean => r >= s.data.first && r <= s.data.last;
  for (const k of kinds) {
    for (const r of k.sections) if (within(r)) sections.add(r);
    for (const r of k.entries) if (within(r)) entries.add(r);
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

/**
 * A region's lines at once; its columns, key and labels, which read every cell of it, as they are asked for. `sure`: its
 * confidence where that is known.
 */
function regionOf(sheet: SheetModel, model: WorkbookModel, s: RegionShape, scope: () => Scope, sure: (() => Region["confidence"]) | null): Region {
  const range = rangeOf(sheet, s);
  const kinds = later(() => rowKinds(sheet, model.styles, s));
  const across = later(() => runsAcross(sheet, s));
  const ctx: ProfileContext = {
    sheet,
    styles: model.styles,
    shape: s,
    get sections() {
      return kinds().sections;
    },
    get entries() {
      return kinds().entries;
    },
    get across() {
      return across();
    },
  };
  const columns = later(() =>
    Array.from({ length: s.right - s.left + 1 }, (_, k) => profileOf(ctx, s.left + k, headerText(sheet, model, s, s.left + k))),
  );
  const key = later(() => keyColumn(columns(), sheet, s, kinds().sections));
  const labels = later(() => labelColumns(columns(), key(), sheet, s));
  const confidence = later((): Region["confidence"] => {
    if (sure !== null) return sure();
    const dataRows = Array.from({ length: s.data.last - s.data.first + 1 }, (_, k) => s.data.first + k);
    const alike = dataRows.length >= DETECTION.highRows && (s.source === "excel_table" || typedAlike(scope(), s.header, dataRows, s));
    return alike ? "high" : "low";
  });
  return {
    id: (s.table?.name ?? formatA1(range, sheet.name)) as RegionId,
    sheet: sheet.key,
    range,
    source: s.source,
    get confidence() {
      return confidence();
    },
    title: titleCells(sheet, range),
    headerRow: s.header?.last ?? null,
    data: s.data,
    totalRow: s.totals?.first ?? null,
    get keyColumn() {
      return key();
    },
    get labelColumns() {
      return labels();
    },
    get columns() {
      return columns();
    },
  };
}

interface FoundRegions extends Found {
  readonly regions: readonly Region[];
}

function findIn(sheet: SheetModel, model: WorkbookModel): FoundRegions {
  const scope = later(() => scopeOf(gridOf(sheet, model.styles), []));
  const before = foundBefore(sheet, model, (_was, found) => found as FoundRegions);
  if (before !== null) {
    const { regions } = before;
    return { ...before, regions: before.shapes.map((s, k) => regionOf(sheet, model, s, scope, () => regions[k]?.confidence ?? "low")) };
  }
  const g = gridOf(sheet, model.styles);
  const found = sheet.kind === "worksheet" || sheet.kind === "macrosheet" ? regionShapes(g, sheet.tables) : [];
  const shapes = [...found, ...formShapes(scopeOf(g, found))];
  return { shapes, counting: g.counting, regions: shapes.map((s) => regionOf(sheet, model, s, scope, null)) };
}

/** The sheet's regions: tables and detected regions top to bottom, then forms. */
export function regionsOf(sheet: SheetModel, model: WorkbookModel): readonly Region[] {
  // A profile names classes of the workbook's style table, so a sheet the next draft carries over unchanged under a new
  // table is derived again.
  return once(sheet, "regions", [model.styles, model.date1904], () => findIn(sheet, model)).regions;
}

/** Whether a pivot table counts exactly the region's rows, headings and all: whoever drew it says it is a list. */
export const isCounted = (model: WorkbookModel, r: Region): boolean =>
  model.kept.some((k) => k.kind === "pivot_cache" && k.reads.some((a) => a.sheet === r.sheet && a.range.top === (r.headerRow ?? r.data.first) && a.range.bottom === r.data.last && a.range.left >= r.range.left && a.range.right <= r.range.right));
