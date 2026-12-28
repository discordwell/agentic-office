// The looks of a column a save adds to a table: one inside it that holds no value yet, or one right beside it that the
// save fills down half its rows or more. A cell written there with no look of its own takes that of the nearest cell
// of its kind in its row, a formula a formula's, so the column reads as the table's, as a person who types into a
// formatted table leaves it. A number typed in a form keeps that number format, and a plain one takes the format the
// row's other numbers all have where that shows it whole; a formula takes the format of what it reads where its result
// is of the same kind: a sum, a difference or a product, never a share or a count.
import type { CellAt, RangeAt, XfIndex } from "@agentic-office/types";
import { readFormula } from "../formula/index.ts";
import { isFilled, kindOf } from "../regions/grid.ts";
import { regionsOf } from "../regions/regions.ts";
import { listsIn, narrowed } from "../regions/side-lists.ts";
import { sheetNames } from "../regions/validations.ts";
import { formatKind, type CellModel, type Region, type SheetModel, type StyleTable } from "../sml/index.ts";
import { startXf } from "./classes.ts";
import { sheetOf, type CellWrite, type PlanContext } from "./context.ts";

type Content = NonNullable<CellWrite["content"]>;
/** A write into a cell with no value and no look, and its place among the writes. */
interface Bare {
  readonly at: CellAt;
  readonly content: Content;
  readonly xf: XfIndex;
  readonly k: number;
}

/** The rows of the data that must be written in a column beside a table before it is the table's. */
const ROWS = 2;
/** The most stretches of one column the receipt names each; a column of more is named whole. */
const RUNS = 2;
/** Functions whose result is of the kind of what they read. */
const SAME_KIND = new Set(["SUM", "ROUND", "ROUNDUP", "ROUNDDOWN", "MIN", "MAX", "ABS", "AVERAGE", "IF", "IFERROR"]);

const PLAIN = 0 as XfIndex;

const within = (r: Region, row: number): boolean => row >= r.range.top && row <= r.range.bottom;
const isData = (r: Region, row: number): boolean => row >= r.data.first && row <= r.data.last;

/** Whether the column holds a value in the region's data rows. */
function holds(sheet: SheetModel, r: Region, col: number): boolean {
  for (let row = r.data.first; row <= r.data.last; row++) if (isFilled(sheet.cells.get(row, col))) return true;
  return false;
}

/** The writes of `bare` in columns the save adds to the region: empty ones inside it, then those side by side after it. */
function added(sheet: SheetModel, r: Region, bare: readonly Bare[]): Bare[] {
  const rows = bare.filter((b) => within(r, b.at.row));
  const inside = rows.filter(
    ({ at }) => at.col >= r.range.left && at.col <= r.range.right && !(isData(r, at.row) && holds(sheet, r, at.col)),
  );
  const down = (a: Bare, b: Bare): number => a.at.col - b.at.col || a.at.row - b.at.row;
  const out = [...inside].sort(down);
  for (let col = r.range.right + 1; ; col++) {
    const here = rows.filter((b) => b.at.col === col);
    const data = here.filter((b) => isData(r, b.at.row)).length;
    if (data < ROWS || data * 2 < r.data.last - r.data.first + 1 || holds(sheet, r, col)) return out;
    for (const b of here.sort(down)) out.push(b);
  }
}

/** The row's cell the written one is like: of its kind where there is one, a word's not the row's label, the nearest. */
function likeOf(sheet: SheetModel, r: Region, b: Bare, ctx: PlanContext): CellModel | null {
  const row = sheet.cells.row(b.at.row).filter((c) => isFilled(c) && c.at.col >= r.range.left && c.at.col <= r.range.right);
  const text = (c: CellModel): boolean => kindOf(c, ctx.model.styles) === "text";
  const bold = (c: CellModel): boolean => ctx.model.styles.classOf(c.xf)?.font.bold === true;
  const kinds: ((c: CellModel) => boolean)[] =
    b.content.kind === "text"
      ? [(c) => text(c) && c.at.col > r.range.left, (c) => c.at.col > r.range.left]
      : b.content.kind === "formula"
        ? [(c) => c.formula !== null, (c) => !text(c)]
        : [(c) => !text(c) && c.formula === null, (c) => !text(c)];
  for (const kind of [...kinds, (c: CellModel) => !isData(r, b.at.row) || !bold(c)]) {
    const near = row.filter(kind).sort((x, y) => Math.abs(x.at.col - b.at.col) - Math.abs(y.at.col - b.at.col));
    if (near[0] !== undefined) return near[0];
  }
  return null;
}

const keyOf = (at: CellAt): string => `${String(at.sheet)}!${at.row},${at.col}`;

/**
 * The number format of what a formula reads, its result being of that kind, or null: money before a plain number.
 * `given` holds those of the cells this pass gave a look; what reads another empty cell is of no known kind.
 */
function formatRead(ctx: PlanContext, sheet: SheetModel, stored: string, given: ReadonlyMap<string, string>): string | null {
  const reading = readFormula(stored, sheetNames(ctx.model));
  if (!reading.parsed || stored.includes("/") || !reading.functions.every((f) => SAME_KIND.has(f))) return null;
  const codes = reading.refs.map((ref) => {
    if (ref.kind !== "cell" && ref.kind !== "range") return undefined;
    const at = { sheet: ref.sheet ?? sheet.key, row: ref.range.top, col: ref.range.left };
    const c = sheetOf(ctx.model, at.sheet)?.cells.get(at.row, at.col);
    return isFilled(c) ? (ctx.model.styles.xf(c.xf)?.code ?? "General") : given.get(keyOf(at));
  });
  if (!codes.every((c) => c !== undefined) || codes.some((c) => ["date", "time"].includes(formatKind(c)))) return null;
  const amounts = codes.filter((c) => !c.includes("%"));
  const from = amounts.length > 0 ? amounts : codes;
  const same = from.every((c) => c === from[0]) ? from[0] : undefined;
  return from.find((c) => /[$£€¥]/u.test(c)) ?? from.find((c) => c.includes("0.0")) ?? same ?? null;
}

/** The number format two or more numbers of the row all have, no percentage and no date, where it shows `n` whole. */
function formatShared(ctx: PlanContext, sheet: SheetModel, r: Region, row: number, n: number): string | null {
  const codes = sheet.cells.row(row).flatMap((c) => {
    const number = isFilled(c) && within(r, row) && c.at.col >= r.range.left && c.at.col <= r.range.right;
    return number && kindOf(c, ctx.model.styles) === "number" ? [ctx.model.styles.xf(c.xf)?.code ?? "General"] : [];
  });
  const [code, ...more] = codes;
  if (code === undefined || more.length === 0 || more.some((c) => c !== code) || code.includes("%")) return null;
  const decimals = /0\.(0+)/u.exec(code)?.[1]?.length ?? 0;
  return Number(n.toFixed(decimals)) === n ? code : null;
}

/** The number format a write takes from what is beside it, or null: it keeps its own. */
function formatOf(ctx: PlanContext, sheet: SheetModel, r: Region, b: Bare, given: ReadonlyMap<string, string>): string | null {
  if (b.content.kind === "formula") return formatRead(ctx, sheet, b.content.stored, given);
  return b.content.kind === "number" && b.xf === 0 ? formatShared(ctx, sheet, r, b.at.row, b.content.n) : null;
}

/** A cell written beside one of its row's, and whether it took a look from it: a plain cell has none to give. */
interface Beside {
  readonly at: CellAt;
  readonly like: CellAt;
  readonly took: boolean;
}
/** Cells of columns side by side that took the look of others in their rows. */
export interface LookBeside {
  readonly at: RangeAt;
  readonly like: RangeAt;
}
/** The cells of one column from the first that took a look to the last, cut where the column they are like changes. */
function runsOf(column: readonly Beside[]): (readonly Beside[])[] {
  const runs: Beside[][] = [];
  for (const b of column) {
    const run = runs.at(-1);
    if (run?.[0]?.like.col === b.like.col) run.push(b);
    else runs.push([b]);
  }
  const took = runs.map(trimmed).filter((run) => run.length > 0);
  return took.length > RUNS ? [trimmed(column)] : took;
}

const trimmed = (cells: readonly Beside[]): readonly Beside[] =>
  cells.slice(cells.findIndex((b) => b.took), cells.findLastIndex((b) => b.took) + 1);

/** The cells that took a look, given by column, as blocks beside those they are like; columns side by side alike are one. */
function blocksOf(beside: readonly Beside[]): LookBeside[] {
  const blocks: { at: RangeAt; readonly like: RangeAt }[] = [];
  for (const run of [...Map.groupBy(beside, (b) => b.at.col).values()].flatMap(runsOf)) {
    const [first, last] = [run[0], run.at(-1)];
    if (first === undefined || last === undefined) continue;
    const { sheet, row, col } = first.at;
    const from = run.map((b) => b.like.col);
    const at = { sheet, top: row, left: col, bottom: last.at.row, right: col };
    const like = { ...at, left: from.reduce((x, y) => Math.min(x, y)), right: from.reduce((x, y) => Math.max(x, y)) };
    const on = blocks.find((b) => b.at.right + 1 === col && sameRange(b.like, like));
    if (on === undefined) blocks.push({ at, like });
    else on.at = { ...on.at, right: col };
  }
  return blocks;
}

const sameRange = (a: RangeAt, b: RangeAt): boolean =>
  a.top === b.top && a.bottom === b.bottom && a.left === b.left && a.right === b.right;

/** What a cell can take of the look `xf` beside it, as text to compare: not its number format, its colour with `ink` alone. */
export function lookToTake(styles: StyleTable, xf: XfIndex, ink: boolean): string {
  const s = styles.classOf(xf);
  return JSON.stringify([s && { ...s.font, color: ink ? s.font.color : null }, s?.fill, s?.border, s?.align]);
}

/** The colour of the row's label where a formula takes it, standing beside a typed number of another; null: it does not. */
function labelColor(ctx: PlanContext, sheet: SheetModel, r: Region, b: Bare, like: CellModel): { color: string | null } | null {
  const color = (c: CellModel): string | null => ctx.model.styles.classOf(c.xf)?.font.color ?? null;
  const label = sheet.cells.get(b.at.row, r.range.left);
  const typed = b.content.kind === "formula" && like.formula === null && isFilled(label);
  return typed && color(label) !== color(like) ? { color: color(label) } : null;
}

/** The look of `like` with the number format `format` and the colour `ink` where they are given. */
function lookLike(ctx: PlanContext, b: Bare, like: CellModel, format: string | null, ink: { color: string | null } | null): XfIndex {
  const props = { ...(format === null ? {} : { numberFormat: format }), ...ink };
  const look = ctx.styles.withNumberOf(like.xf, b.xf);
  return Object.keys(props).length === 0 ? look : ctx.styles.withProps(look, props);
}

/** Gives the writes from place `from` on that add a column to a table the look of their rows, and says which. */
export function lookAdded(ctx: PlanContext, writes: CellWrite[], from: number): LookBeside[] {
  const out: LookBeside[] = [];
  const bySheet = Map.groupBy(
    writes.flatMap((w, k): Bare[] => (k < from || w.content === undefined ? [] : [{ at: w.at, content: w.content, xf: w.xf, k }])),
    (b) => b.at.sheet,
  );
  for (const [key, all] of bySheet) {
    const sheet = sheetOf(ctx.model, key);
    if (sheet === undefined) continue;
    // An empty cell the file holds, as a copy of a sheet leaves an emptied figure, has its look: plain.
    const bare = all.filter(
      (b) => b.content.kind !== "empty" && startXf(sheet, b.at) === 0 && sheet.cells.get(b.at.row, b.at.col) === undefined,
    );
    const given = new Map<string, string>();
    // Of two lists side by side neither has a look for what is written in the other's columns.
    const regions = bare.length === 0 ? [] : regionsOf(sheet, ctx.model).flatMap((r) => { const lists = listsIn(sheet, ctx.model, r); return lists.length === 0 ? [r] : lists.map((l) => narrowed(r, [l])); });
    for (const r of regions) {
      if (r.source === "form" || r.confidence !== "high") continue;
      const beside: Beside[] = [];
      for (const b of added(sheet, r, bare)) {
        const like = likeOf(sheet, r, b, ctx);
        const w = writes[b.k];
        if (like === null || w === undefined || w.xf !== b.xf) continue;
        const ink = labelColor(ctx, sheet, r, b, like);
        const look = (xf: XfIndex): string => lookToTake(ctx.model.styles, xf, ink === null);
        beside.push({ at: b.at, like: like.at, took: look(like.xf) !== look(PLAIN) });
        if (like.xf === PLAIN) continue;
        const format = formatOf(ctx, sheet, r, b, given);
        if (format !== null) given.set(keyOf(b.at), format);
        writes[b.k] = { ...w, xf: lookLike(ctx, b, like, format, ink) };
      }
      out.push(...blocksOf(beside));
    }
  }
  return out;
}
