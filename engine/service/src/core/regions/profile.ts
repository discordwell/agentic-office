// Column profiles: one per column of a region, over its data rows. Its header, type, role, formula group, class and
// dominant xf, validation, how many cells are filled and which are blank, a text column's values when at most 8,
// whether it holds codes, its total, and its departures. A formula column is one whose group covers at least half
// the data rows.
import type { ColumnType } from "@agentic-office/contracts";
import type { Area, StyleClassId, XfIndex } from "@agentic-office/types";
import { FORMULA, type CellModel, type CellRows, type ColumnProfile, type SheetModel, type StyleTable, type Validation } from "../sml/index.ts";
import { columnDepartures } from "./departures.ts";
import { later } from "../later.ts";
import type { RegionShape } from "./detect.ts";
import { filledRows, isFilled, type CellKind } from "./grid.ts";
import { placeFrom } from "./grid-rows.ts";
import { hasWords, isSeen, kindSeen, placeOf, seenIn, textAt } from "./seen.ts";
import { columnGroup } from "./groups.ts";

const SHARE = 0.8;
const LISTED_VALUES = 8;
const LISTED_BLANKS = 5;

export interface ProfileContext {
  readonly sheet: SheetModel;
  readonly styles: StyleTable;
  readonly shape: RegionShape;
  /** Rows of the data whose only filled cell in the region is one label: section headings, never blanks. */
  readonly sections: ReadonlySet<number>;
  /** Data rows that hold something in the region and are no section heading. */
  readonly entries: ReadonlySet<number>;
  /** Its formulas run across, one series per row, as a model's do: a column holds no one kind of value. */
  readonly across: boolean;
}

/** The data cells of a column, top to bottom, and the data rows that leave it empty. */
function cellsOf(ctx: ProfileContext, col: number): { cells: CellModel[]; empty: number[] } {
  const cells: CellModel[] = [];
  const empty: number[] = [];
  for (let r = ctx.shape.data.first; r <= ctx.shape.data.last; r++) {
    const c = ctx.sheet.cells.get(r, col);
    if (isFilled(c)) cells.push(c);
    else if (!ctx.sections.has(r) && (ctx.entries.has(r) || ctx.sheet.cells.row(r).some(isFilled))) empty.push(r);
  }
  return { cells, empty };
}

/** A column's filled cells over the data rows, counted without one of them made. */
class Filled {
  count = 0;
  /** Those a formula fills: with their own, or as a member of a spill or legacy array. */
  computed = 0;
  readonly #kinds = new Map<Exclude<CellKind, "error">, number>();
  readonly #xfs = new Map<XfIndex, number>();
  /** The texts and how often each stands there; null once they are too many to list. */
  #texts: Map<string, number> | null = new Map();
  #worded = 0;
  #digits = 0;
  #isCoded = false;

  add(code: number, xf: XfIndex, isComputed: boolean, text: () => string): void {
    this.count++;
    if (isComputed) this.computed++;
    const kind = kindSeen(code);
    if (kind !== "error") this.#kinds.set(kind, (this.#kinds.get(kind) ?? 0) + 1);
    this.#xfs.set(xf, (this.#xfs.get(xf) ?? 0) + 1);
    if (!hasWords(code)) return;
    const t = text();
    this.#worded++;
    if (/^\d+$/u.test(t)) {
      this.#digits++;
      if (t.length > 1 && t.startsWith("0")) this.#isCoded = true;
    }
    if (this.#texts === null) return;
    this.#texts.set(t, (this.#texts.get(t) ?? 0) + 1);
    if (this.#texts.size > LISTED_VALUES) this.#texts = null;
  }

  get type(): ColumnType {
    const all = [...this.#kinds.values()].reduce((a, b) => a + b, 0);
    if (all === 0) return "empty";
    const [kind, most] = [...this.#kinds.entries()].sort((a, b) => b[1] - a[1])[0] ?? ["mixed", 0];
    return most >= SHARE * all ? kind : "mixed";
  }

  get xf(): XfIndex {
    return mostUsed(this.#xfs);
  }

  get values(): ColumnProfile["values"] {
    const texts = this.#texts;
    return texts === null || texts.size === 0 ? null : { distinct: texts.size, top: [...texts].map(([text, rows]) => ({ text, rows })) };
  }

  get codes(): boolean {
    return this.#isCoded && this.#digits >= SHARE * this.#worded;
  }
}

/** The data rows of a column gone through once: its filled cells counted, and the data rows that leave it empty. */
function filledIn({ sheet, styles, shape, sections, entries }: ProfileContext, col: number): { readonly filled: Filled; readonly empty: readonly number[] } {
  const filled = new Filled();
  const empty: number[] = [];
  let row = shape.data.first;
  const pass = (to: number): void => {
    for (; row < to; row++) if (!sections.has(row) && (entries.has(row) || sheet.cells.row(row).some(isFilled))) empty.push(row);
  };
  for (const p of sheet.cells.parts) {
    const seen = seenIn(p, styles);
    for (let k = placeFrom(seen.rows, shape.data.first); k < seen.rows.length && (seen.rows[k] ?? 0) <= shape.data.last; k++) {
      const n = placeOf(seen, k, col);
      const code = n < 0 ? 0 : (seen.codes[n] ?? 0);
      if (!isSeen(code)) continue;
      const own = seen.rows[k] ?? 0;
      pass(own);
      row = own + 1;
      filled.add(code, (seen.xfs[n] ?? 0) as XfIndex, isComputed(p, n, own, col), () => textAt(p, n, own, col));
    }
  }
  pass(shape.data.last + 1);
  return { filled, empty };
}

function isComputed(p: CellRows, n: number, row: number, col: number): boolean {
  if (p.columns !== undefined && p.isPlain === true) return ((p.columns.kinds[n] ?? 0) & FORMULA) !== 0;
  const c = p.get(row, col);
  return c !== undefined && (c.input.kind === "formula" || c.role !== "own");
}

/** The most used xf of the cells, else 0. */
export function dominantXf(cells: readonly CellModel[]): XfIndex {
  const n = new Map<XfIndex, number>();
  for (const c of cells) n.set(c.xf, (n.get(c.xf) ?? 0) + 1);
  return mostUsed(n);
}
function mostUsed(n: ReadonlyMap<XfIndex, number>): XfIndex {
  let best = 0 as XfIndex;
  let most = 0;
  for (const [xf, k] of n)
    if (k > most) {
      best = xf;
      most = k;
    }
  return best;
}

function validationOf(
  sheet: SheetModel,
  col: number,
  first: number,
  last: number,
): Validation | null {
  const half = (last - first + 1) / 2;
  return (
    sheet.validations.find((v) =>
      v.at.some(
        (a) =>
          a.left <= col &&
          a.right >= col &&
          Math.min(a.bottom, last) - Math.max(a.top, first) + 1 >= half,
      ),
    ) ?? null
  );
}

/**
 * Whether a data row of column `col` outside rows `top` to `bottom` holds a formula over a range of that column: a
 * group's own total, so the column's data rows hold groups, and a total over them all would count a group twice.
 */
function grouped(
  sheet: SheetModel,
  col: number,
  data: { first: number; last: number },
  top: number,
  bottom: number,
): boolean {
  for (let row = data.first; row <= data.last; row++) {
    if (row >= top && row <= bottom) continue;
    const refs = sheet.cells.get(row, col)?.formula?.refs ?? [];
    if (
      refs.some(
        (r) =>
          r.kind === "range" &&
          r.range.left === col &&
          r.range.right === col &&
          r.range.bottom > r.range.top &&
          (r.sheet === null || r.sheet === sheet.key),
      )
    )
      return true;
  }
  return false;
}

/**
 * What a total's formula covers of the column's data rows. A total over part of them, under data rows that hold other
 * groups' totals, is its group's total, as the column's other totals are: no part of the rows it should cover. Rows
 * with nothing in the column are none it leaves out, and a formula that reads two of the column's areas picks its rows.
 */
function covers(
  c: CellModel,
  col: number,
  data: { first: number; last: number },
  sheet: SheetModel,
): "all_data_rows" | "partial" | "other" {
  const refs = c.formula?.refs ?? [];
  if (refs.some((r) => r.kind === "structured")) return "all_data_rows";
  const areas = new Map<string, Area>();
  for (const r of refs)
    if ((r.kind === "range" || r.kind === "cell") && (r.sheet === null || r.sheet === c.at.sheet))
      if (r.range.left === col && r.range.right === col) areas.set(`${r.range.top}:${r.range.bottom}`, r.range);
  const all = [...areas.values()];
  if (all.some((a) => a.top === data.first && a.bottom === data.last)) return "all_data_rows";
  const [a] = all;
  if (a === undefined || all.length > 1 || a.top < data.first || a.bottom > data.last || a.top === a.bottom)
    return "other";
  const filled = filledRows(sheet, col, data);
  if (filled.every((row) => row >= a.top && row <= a.bottom)) return "all_data_rows";
  return grouped(sheet, col, data, a.top, a.bottom) ? "other" : "partial";
}

function totalOf(ctx: ProfileContext, col: number): ColumnProfile["total"] {
  const row = ctx.shape.totals?.first;
  const c = row === undefined ? undefined : ctx.sheet.cells.get(row, col);
  if (c === undefined || c.input.kind !== "formula") return null;
  return { at: c.at, formula: c.input.text, covers: covers(c, col, ctx.shape.data, ctx.sheet) };
}

type Read = Omit<ColumnProfile, "col" | "header" | "total" | "departures">;

/** What reads the column's every row. */
function readColumn(ctx: ProfileContext, col: number): Read {
  const { sheet, styles, shape } = ctx;
  const { filled, empty } = filledIn(ctx, col);
  const rows = shape.data.last - shape.data.first + 1;
  const group = columnGroup(sheet.key, sheet.cells, col, shape.data, ctx);
  const { type, xf } = filled;
  // A column most of whose cells a formula fills is a formula column even with no one pattern: a formula per row, or a
  // spill. Only a shared pattern is its group.
  const shared = group !== null && group.cells * 2 >= rows;
  const role =
    shared || filled.computed * 2 >= rows
      ? "formula"
      : type === "text"
        ? "label"
        : "input";
  return {
    type,
    role,
    group: shared ? group : null,
    style: styles.classOf(xf)?.id ?? ("S1" as StyleClassId),
    dominantXf: xf,
    validation: validationOf(sheet, col, shape.data.first, shape.data.last),
    filled: filled.count,
    blanks: {
      rows: empty.slice(0, LISTED_BLANKS),
      more: Math.max(0, empty.length - LISTED_BLANKS),
    },
    values: type === "text" ? filled.values : null,
    codes: filled.codes,
  };
}

/** A column's heading at once, and what is told of its cells as it is first asked for. */
export function profileOf(ctx: ProfileContext, col: number, header: string | null): ColumnProfile {
  const total = later(() => totalOf(ctx, col));
  const read = later(() => readColumn(ctx, col));
  const departures = later(() => {
    const { cells, empty } = cellsOf(ctx, col);
    return columnDepartures(ctx, { ...read(), col, header, total: total() }, cells, empty);
  });
  return {
    col,
    header,
    get total() {
      return total();
    },
    get type() {
      return read().type;
    },
    get role() {
      return read().role;
    },
    get group() {
      return read().group;
    },
    get style() {
      return read().style;
    },
    get dominantXf() {
      return read().dominantXf;
    },
    get validation() {
      return read().validation;
    },
    get filled() {
      return read().filled;
    },
    get blanks() {
      return read().blanks;
    },
    get values() {
      return read().values;
    },
    get codes() {
      return read().codes;
    },
    get departures() {
      return departures();
    },
  };
}
