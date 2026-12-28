// No word goes without a word: what one side has typed and neither took out stands in the file made, or a clash tells it.
// Values are counted over the whole workbook, whatever cells they are in, so nothing that the join does is taken on trust.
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

export interface Lost {
  /** The values that a side has, that neither took out, and that the file made has nowhere: "tGig 1", "n24". */
  readonly words: readonly string[];
  /** Whether a text of `now` stands in no cell any more, so that the table of texts has one that nobody reads. */
  readonly texts: boolean;
  /** The values that `now` has fewer of than the base. */
  readonly fewer: ReadonlySet<string>;
}

/** `typed`: the values that `theirs` typed, where not all it did is asked for: then what goes is counted, and not what is missing of the rest. */
export function lostIn({ base, theirs, now, made }: Readonly<Record<"base" | "theirs" | "now" | "made", WorkbookModel>>, typed: readonly string[] | null): Lost {
  const [did, meanwhile, done] = [moreIn(base, theirs), moreIn(base, now), moreIn(now, made)];
  const gone = new Set<string>(typed ?? []);
  for (const [sign, n] of done) if (n < 0) gone.add(sign);
  if (typed === null) for (const [sign, n] of did) if (n > 0 && (done.get(sign) ?? 0) <= 0) gone.add(sign);
  if (gone.size > 0) for (const s of made.sheets) for (const line of rowLines(s)) for (const sign of line.signs) gone.delete(sign);
  const isLost = (sign: string): boolean => (meanwhile.get(sign) ?? 0) >= 0 && (typed === null ? (did.get(sign) ?? 0) >= 0 : typed.includes(sign));
  return { words: [...gone].filter(isLost), texts: [...gone].some((sign) => sign.startsWith("t") && (done.get(sign) ?? 0) < 0), fewer: new Set([...meanwhile].flatMap(([sign, n]) => (n < 0 ? [sign] : []))) };
}

/** A value that a side typed, and what stands beside it there: in its row, over and under it, and at the head of its column. */
interface Beside {
  readonly sign: string;
  readonly row: ReadonlySet<string>;
  readonly near: ReadonlySet<string>;
}

const signIn = (line: Line | undefined, col: number): string => { const k = line?.at.indexOf(col) ?? -1; return k < 0 ? "" : (line?.signs[k] ?? ""); };
const words = (signs: readonly string[]): Set<string> => new Set(signs.filter((s) => s !== "" && s !== FORMULA));
/** What stands over and under a cell of a sheet, and at the head of its column. */
function nearOf(lines: readonly Line[], byRow: ReadonlyMap<number, Line>, row: number, col: number): string[] {
  return [signIn(byRow.get(row - 1), col), signIn(byRow.get(row + 1), col), signIn(lines.find((l) => l.at.includes(col)), col)];
}

/**
 * The values typed on a sheet of `theirs`, by the places `at` there, that stand in the file made beside nothing they stood
 * beside: they came into another row. No pairing of rows has a part in it, so it finds what a wrong one did. `fewer`: the
 * values that `now` has fewer of than the base; one of those may have stood there, and tells nothing.
 */
export function strayIn(theirs: SheetModel, at: readonly { readonly row: number; readonly col: number }[], made: WorkbookModel, fewer: ReadonlySet<string> = new Set()): string[] {
  if (at.length === 0) return [];
  const lines = rowLines(theirs);
  const byRow = new Map(lines.map((l) => [l.n, l]));
  const all = at.flatMap(({ row, col }): Beside[] => {
    const line = byRow.get(row);
    const sign = signIn(line, col);
    if (line === undefined || sign === "" || sign === FORMULA) return [];
    const own = words(line.signs.filter((s, k) => line.at[k] !== col && !fewer.has(s)));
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
          if (line.signs.some((x, j) => j !== k && b.row.has(x)) || nearOf(its, rows, line.n, line.at[k] ?? 0).some((x) => b.near.has(x))) left.delete(b);
        }
  }
  return [...new Set([...left.keys()].map((b) => b.sign))];
}
