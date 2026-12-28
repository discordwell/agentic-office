// No word goes without a word: what one side has typed and neither took out stands in the file made, or a clash tells it.
// Values are counted over the whole workbook, whatever cells they are in, so nothing that the join does is taken on trust.
import { sameFigure } from "../book-pairs/diff.ts";
import { FORMULA, rowLines, type Line } from "../book-pairs/signs.ts";
import type { SheetModel, WorkbookModel } from "../sml/index.ts";

/** How many more cells hold each typed value in `b` than in `a`. A row that is the same in both is passed over. */
function moreIn(a: WorkbookModel, b: WorkbookModel): ReadonlyMap<string, number> {
  const out = new Map<string, number>();
  const put = (line: Line, by: number): void => {
    for (const sign of line.signs) if (sign !== FORMULA) out.set(sign, (out.get(sign) ?? 0) + by);
  };
  const others = new Map(a.sheets.map((s) => [s.key, rowLines(s)]));
  for (const s of b.sheets) {
    const [was, is] = [others.get(s.key) ?? [], rowLines(s)];
    others.delete(s.key);
    let k = 0;
    for (const line of is) {
      for (let old = was[k]; old !== undefined && old.n < line.n; old = was[++k]) put(old, -1);
      const old = was[k];
      if (old?.n === line.n) k++;
      if (old === line) continue;
      if (old?.n === line.n) put(old, -1);
      put(line, 1);
    }
    for (const old of was.slice(k)) put(old, -1);
  }
  for (const lines of others.values()) for (const line of lines) put(line, -1);
  return out;
}

const fewerOf = (more: ReadonlyMap<string, number>): ReadonlySet<string> => new Set([...more].flatMap(([sign, n]) => (n < 0 ? [sign] : [])));

const figureOf = (sign: string): number => Number(sign.slice(1));
/** The figures of `signs` that stand in the workbook with another last digit, as some program wrote them. */
function sameIn(m: WorkbookModel, signs: ReadonlySet<string>): string[] {
  const all = [...signs].filter((s) => s.startsWith("n")).sort((a, b) => figureOf(a) - figureOf(b));
  const found = new Set<string>();
  if (all.length > 0)
    for (const s of m.sheets)
      for (const line of rowLines(s))
        for (const sign of line.signs) {
          if (!sign.startsWith("n")) continue;
          const n = figureOf(sign);
          let [lo, hi] = [0, all.length];
          while (lo < hi) {
            const mid = (lo + hi) >> 1;
            if (figureOf(all[mid] ?? "") < n) lo = mid + 1;
            else hi = mid;
          }
          for (const x of [all[lo - 1], all[lo]]) if (x !== undefined && sameFigure(figureOf(x), n)) found.add(x);
        }
  return [...found];
}

export interface Lost {
  /** The values that a side has, that neither took out, and that the file made has nowhere: "tGig 1", "n24". */
  readonly words: readonly string[];
  /** Whether a text of `now` stands in no cell any more, so that the table of texts has one that nobody reads. */
  readonly texts: boolean;
  /** The values that each side has fewer of than the base. */
  readonly fewer: Readonly<Record<"theirs" | "now", ReadonlySet<string>>>;
}

/** `typed`: the values that `theirs` typed, where not all it did is asked for: then what goes is counted, and not what is missing of the rest. */
export function lostIn({ base, theirs, now, made }: Readonly<Record<"base" | "theirs" | "now" | "made", WorkbookModel>>, typed: readonly string[] | null): Lost {
  const [did, meanwhile, done] = [moreIn(base, theirs), moreIn(base, now), moreIn(now, made)];
  const gone = new Set<string>(typed ?? []);
  for (const [sign, n] of done) if (n < 0) gone.add(sign);
  if (typed === null) for (const [sign, n] of did) if (n > 0 && (done.get(sign) ?? 0) <= 0) gone.add(sign);
  if (gone.size > 0) for (const s of made.sheets) for (const line of rowLines(s)) for (const sign of line.signs) gone.delete(sign);
  for (const sign of sameIn(made, gone)) gone.delete(sign);
  const isLost = (sign: string): boolean => (meanwhile.get(sign) ?? 0) >= 0 && (typed === null ? (did.get(sign) ?? 0) >= 0 : typed.includes(sign));
  return { words: [...gone].filter(isLost), texts: [...gone].some((sign) => sign.startsWith("t") && (done.get(sign) ?? 0) < 0), fewer: { theirs: fewerOf(did), now: fewerOf(meanwhile) } };
}

/** A value that a side typed, and what stands beside it there: in its row, over and under it, and at the head of its column. */
interface Beside {
  readonly sign: string;
  readonly row: ReadonlySet<string>;
  readonly near: ReadonlySet<string>;
}

const signIn = (line: Line | undefined, col: number): string => { const k = line?.at.indexOf(col) ?? -1; return k < 0 ? "" : (line?.signs[k] ?? ""); };
/** Figures as far as every program writes them. */
const plain = (sign: string): string => (sign.startsWith("n") ? `n${figureOf(sign).toPrecision(12)}` : sign);
const words = (signs: readonly string[]): Set<string> => new Set(signs.filter((s) => s !== "" && s !== FORMULA).map(plain));
/** What stands over and under a cell of a sheet, and at the head of its column. */
function nearOf(lines: readonly Line[], byRow: ReadonlyMap<number, Line>, row: number, col: number): string[] {
  return [signIn(byRow.get(row - 1), col), signIn(byRow.get(row + 1), col), signIn(lines.find((l) => l.at.includes(col)), col)];
}

/** The columns that stand together with one, up to a blank one on either side; every column where only one such run is of two and more. */
function runsOf(lines: readonly Line[]): (col: number) => (other: number) => boolean {
  const filled = new Set(lines.flatMap((l) => l.at));
  const runs: { left: number; right: number }[] = [];
  for (const c of [...filled].sort((a, b) => a - b)) {
    const last = runs.at(-1);
    if (last !== undefined && last.right === c - 1) last.right = c;
    else runs.push({ left: c, right: c });
  }
  if (runs.filter((r) => r.right > r.left).length < 2) return () => () => true;
  return (col) => { const own = runs.find((r) => col >= r.left && col <= r.right); return (other) => own !== undefined && other >= own.left && other <= own.right; };
}

/**
 * The values typed on a sheet of one side, by the places `at` there, that stand in the file made beside nothing they stood
 * beside: they came into another row. No pairing of rows has a part in it, so it finds what a wrong one did. `fewer`: the
 * values that the other side has fewer of than the base; one of those may have stood there, and tells nothing.
 */
export function strayIn(side: SheetModel, at: readonly { readonly row: number; readonly col: number }[], made: WorkbookModel, fewer: ReadonlySet<string> = new Set()): string[] {
  if (at.length === 0) return [];
  const lines = rowLines(side);
  const isWith = runsOf(lines);
  const byRow = new Map(lines.map((l) => [l.n, l]));
  const all = at.flatMap(({ row, col }): Beside[] => {
    const line = byRow.get(row);
    const sign = signIn(line, col);
    if (line === undefined || sign === "" || sign === FORMULA) return [];
    const isOwn = isWith(col);
    const own = words(line.signs.filter((s, k) => line.at[k] !== col && isOwn(line.at[k] ?? 0) && !fewer.has(s)));
    const near = words(nearOf(lines, byRow, row, col).filter((s) => s !== sign && !fewer.has(s)));
    return own.size + near.size === 0 ? [] : [{ sign, row: own, near }];
  });
  const left = new Map(all.map((b) => [b, true]));
  const bySign = Map.groupBy(all, (b) => b.sign);
  for (const s of made.sheets) {
    const its = rowLines(s);
    let rows: ReadonlyMap<number, Line> | null = null;
    for (const line of its)
      for (const [k, sign] of line.signs.entries())
        for (const b of bySign.get(sign) ?? []) {
          if (!left.has(b)) continue;
          rows ??= new Map(its.map((l) => [l.n, l]));
          if (line.signs.some((x, j) => j !== k && b.row.has(plain(x))) || nearOf(its, rows, line.n, line.at[k] ?? 0).some((x) => b.near.has(plain(x)))) left.delete(b);
        }
  }
  return left.size === 0 ? [] : [...new Set([...left.keys()].filter((b) => isElsewhere(b, made)).map((b) => b.sign))];
}

/**
 * Whether a value that stands beside nothing it stood beside came into another row. What stands nowhere in the file made,
 * as where both sides wrote it anew, tells nothing of it; and rows may have gone in over and under one that stood alone in
 * its row.
 */
function isElsewhere({ sign, row, near }: Beside, made: WorkbookModel): boolean {
  const all = made.sheets.map((s) => rowLines(s));
  const there = new Set(all.flatMap((lines) => lines.flatMap((l) => l.signs.map(plain))));
  if ([...row].some((x) => there.has(x))) return true;
  const known = [...near].filter((x) => there.has(x));
  const isOver = (lines: readonly Line[], col: number): boolean => lines.some((l) => known.includes(plain(signIn(l, col))));
  return known.length > 0 && !all.some((lines) => lines.some((l) => l.signs.some((x, k) => x === sign && isOver(lines, l.at[k] ?? 0))));
}
