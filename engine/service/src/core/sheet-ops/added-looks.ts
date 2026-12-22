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
import { sheetNames } from "../regions/validations.ts";
import { formatKind, type CellModel, type Region, type SheetModel } from "../sml/index.ts";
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
/** Functions whose result is of the kind of what they read. */
const SAME_KIND = new Set(["SUM", "ROUND", "ROUNDUP", "ROUNDDOWN", "MIN", "MAX", "ABS", "AVERAGE", "IF", "IFERROR"]);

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
    out.push(...here.sort(down));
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

interface Took {
  readonly at: CellAt;
  readonly like: CellAt;
}
/** Cells that took the look of those of one column beside them, row by row. */
export interface LookBeside {
  readonly at: RangeAt;
  readonly like: RangeAt;
}
/** The cells that took a look, given by column, as blocks beside one column's cells. */
function blocksOf(took: readonly Took[]): LookBeside[] {
  const runs: { at: CellAt; like: CellAt; rows: number; cols: number }[] = [];
  for (const { at, like } of took) {
    const run = runs.findLast((x) => x.at.col === at.col);
    if (run?.like.col === like.col && run.at.row + run.rows === at.row) run.rows++;
    else runs.push({ at, like, rows: 1, cols: 1 });
  }
  const blocks: typeof runs = [];
  for (const x of runs) {
    const on = blocks.find(
      (b) => b.at.col + b.cols === x.at.col && b.at.row === x.at.row && b.rows === x.rows && b.like.col === x.like.col,
    );
    if (on === undefined) blocks.push(x);
    else on.cols++;
  }
  const range = (c: CellAt, rows: number, cols: number): RangeAt => ({
    sheet: c.sheet,
    top: c.row,
    left: c.col,
    bottom: c.row + rows - 1,
    right: c.col + cols - 1,
  });
  return blocks.map(({ at, like, rows, cols }) => ({ at: range(at, rows, cols), like: range(like, rows, 1) }));
}

/** The look of `like` with the number format `format`; a formula beside typed numbers takes its row's label's colour. */
function lookLike(ctx: PlanContext, sheet: SheetModel, r: Region, b: Bare, like: CellModel, format: string | null): XfIndex {
  const color = (c: CellModel | undefined): string | null => ctx.model.styles.classOf(c?.xf ?? like.xf)?.font.color ?? null;
  const label = sheet.cells.get(b.at.row, r.range.left);
  const typed = b.content.kind === "formula" && like.formula === null && isFilled(label) && color(label) !== color(like);
  const props = { ...(format === null ? {} : { numberFormat: format }), ...(typed ? { color: color(label) } : {}) };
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
    const took: Took[] = [];
    const given = new Map<string, string>();
    for (const r of bare.length === 0 ? [] : regionsOf(sheet, ctx.model)) {
      if (r.source === "form" || r.confidence !== "high") continue;
      for (const b of added(sheet, r, bare)) {
        const like = likeOf(sheet, r, b, ctx);
        const w = writes[b.k];
        if (like === null || like.xf === 0 || w === undefined || w.xf !== b.xf) continue;
        const format = formatOf(ctx, sheet, r, b, given);
        if (format !== null) given.set(keyOf(b.at), format);
        writes[b.k] = { ...w, xf: lookLike(ctx, sheet, r, b, like, format) };
        took.push({ at: b.at, like: like.at });
      }
    }
    out.push(...blocksOf(took));
  }
  return out;
}
