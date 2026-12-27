// An amount that a row, a sentence or a tax line works out from two other figures it gives, 12 hours at $140 is
// $1,680, once a save changed one of the three and the other two no longer make it. Certain, since they made it
// before: a small number, which two others make by chance, counts only where another row of its table does the same.
import { digitsLike, figuresIn, halfOf, missOf, telling, thousandsIn, worthOf, type FigureIn } from "./figures.ts";
import { sentenceAt, type Place } from "./places.ts";

export interface Unmade {
  readonly place: Place;
  /** Where the amount stands in the place's words, its cell where it is a row's, and what it shows. */
  readonly at: number;
  readonly column: number | null;
  readonly shows: string;
  /** "12 times $140", as it was and as it is, and what that makes now in the amount's form. */
  readonly was: string;
  readonly now: string;
  readonly makes: string;
  /** The amount with those of its two figures that are others now. */
  readonly figures: readonly string[];
}

/** Half a cent, and what a sum in binary is off by. */
const NEAR = 0.0051;
/** Figures of one sentence past which it is a list. */
const MOST = 8;
/** Rows above a tax line its base can stand in. */
const ABOVE = 3;

const valueOf = (f: FigureIn): number => (f.unit === "%" ? Number(f.n) / 100 : Number(f.n));
const made = (a: FigureIn, b: FigureIn): number => valueOf(a) * valueOf(b);
const makes = (a: FigureIn, b: FigureIn, c: FigureIn): boolean => Math.abs(made(a, b) - Number(c.n)) < NEAR;
/** The same of figures that a save wrote, where those in thousands or millions may miss it by their rounding. */
const mayMake = (a: FigureIn, b: FigureIn, c: FigureIn): boolean =>
  Math.abs(made(a, b) - Number(c.n)) < NEAR + halfOf(c, [a, b]) + missOf(([x, y]) => (x === undefined || y === undefined ? 0 : made(x, y)), [a, b]);
/** Whether two figures can make a third: neither is none or one, and an amount is of what one of them is of. */
const factors = (a: FigureIn, b: FigureIn): boolean =>
  ![a, b].some((f) => valueOf(f) === 0 || valueOf(f) === 1) && (a.unit === null || b.unit === null || a.unit === "%" || b.unit === "%");
const words = (a: FigureIn, b: FigureIn): string =>
  a.unit === "%" ? `${a.text} of ${b.text}` : b.unit === "%" ? `${b.text} of ${a.text}` : `${a.text} times ${b.text}`;
/** Whether an amount is large enough that two other figures do not make it by chance. */
const told = (c: FigureIn): boolean => telling(c) || (c.unit !== null && c.unit !== "%" && worthOf(c).n >= 100);

type Three = readonly [a: FigureIn, b: FigureIn, c: FigureIn];
/** `by`: what the file parts its thousands with. */
const unmade = (place: Place, at: number, column: number | null, [a, b, c]: Three, [x, y, z]: Three, by: () => string): Unmade[] =>
  mayMake(x, y, z)
    ? []
    : [{ place, at, column, shows: z.text, was: words(a, b), now: words(x, y), makes: digitsLike(String(Math.round(made(x, y) * 100) / 100), z.text, by()), figures: [z, ...(x.n === a.n ? [] : [x]), ...(y.n === b.n ? [] : [y])].map((f) => f.text) }];

/** The one figure of a cell that gives nothing else but a word of what it counts. */
export function figureOf(cell: string | undefined): FigureIn | null {
  if (cell === undefined || !/^[^\p{L}]*\d[^\p{L}]*(?:\p{L}{1,4}\.?)?$/u.test(cell.trim())) return null;
  const [f, ...more] = figuresIn(cell);
  return f === undefined || more.length > 0 ? null : f;
}

/** The columns of a row whose third figure the first two make. */
function columnsIn(row: Place): (readonly [number, number, number])[] {
  const all = (row.cells ?? []).map(figureOf);
  return all.flatMap((c, k) => {
    if (c === null || c.unit === "%" || row.formulas?.has(k) === true) return [];
    for (let j = k - 1; j > 0; j--)
      for (let i = j - 1; i >= 0; i--) {
        const [a, b] = [all[i], all[j]];
        if (a != null && b != null && factors(a, b) && makes(a, b, c)) return [[i, j, k] as const];
      }
    return [];
  });
}

/** Where a cell's words start in its row's. */
const startOf = (row: Place, column: number): number =>
  (row.cells ?? []).slice(0, column).reduce((n, c) => n + c.length + " | ".length, 0);

const threeOf = (row: Place | undefined, columns: readonly number[]): Three | null => {
  const [a, b, c] = columns.map((n) => figureOf(row?.cells?.[n]));
  return a == null || b == null || c == null ? null : [a, b, c];
};

function inRow(was: Place, now: Place, rows: readonly Place[], by: () => string): Unmade[] {
  if (was.cells?.length !== now.cells?.length) return [];
  return columnsIn(was).flatMap((columns): Unmade[] => {
    const [olds, news] = [threeOf(was, columns), threeOf(now, columns)];
    if (olds === null || news === null) return [];
    const alike = (r: Place): boolean => {
      const three = r === was ? null : threeOf(r, columns);
      return three !== null && factors(three[0], three[1]) && makes(...three);
    };
    const [, , k] = columns;
    return told(olds[2]) || rows.some(alike) ? unmade(now, startOf(now, k) + news[2].at, k, olds, news, by) : [];
  });
}

/** A tax line: its one percent, and in a column under its base the amount that is so much of it. */
function taxed(was: Place, now: Place, rows: readonly Place[], after: ReadonlyMap<string, Place>, by: () => string): Unmade[] {
  const rate = (r: Place): FigureIn | null => {
    const all = /%|\p{L}{4}/u.test(r.text) ? figuresIn(r.text).filter((f) => f.unit === "%") : [];
    return all.length === 1 ? (all[0] ?? null) : null;
  };
  const [p, q] = [rate(was), rate(now)];
  if (p === null || q === null || was.cells?.length !== now.cells?.length) return [];
  const at = rows.indexOf(was);
  return (was.cells ?? []).flatMap((cell, k): Unmade[] => {
    const [c, z] = [figureOf(cell), figureOf(now.cells?.[k])];
    if (c === null || z === null || c.unit === "%" || was.formulas?.has(k) === true) return [];
    for (const base of rows.slice(Math.max(0, at - ABOVE), at).reverse()) {
      const [b, y] = [figureOf(base.cells?.[k]), figureOf(after.get(base.id)?.cells?.[k])];
      if (b !== null && y !== null && b.unit !== "%" && told(c) && makes(p, b, c))
        return unmade(now, startOf(now, k) + z.at, k, [p, b, c], [q, y, z], by);
    }
    return [];
  });
}

function inWords(was: Place, now: Place, by: () => string): Unmade[] {
  const [olds, news] = [figuresIn(was.text), figuresIn(now.text)];
  if (olds.length < 3 || olds.length !== news.length || olds.some((f, i) => f.unit !== news[i]?.unit)) return [];
  const sentence = olds.map((f) => sentenceAt(was.text, f.at));
  return olds.flatMap((c, k): Unmade[] => {
    const same = olds.flatMap((_, i) => (sentence[i] === sentence[k] && i !== k ? [i] : []));
    if (!told(c) || c.unit === "%" || same.length >= MOST) return [];
    for (const i of same)
      for (const j of same) {
        const [a, b, x, y, z] = [olds[i], olds[j], news[i], news[j], news[k]];
        if (i >= j || a === undefined || b === undefined || x === undefined || y === undefined || z === undefined) continue;
        // Bare numbers make one another by chance; an amount of money, or a share, is worked out.
        const worked = c.unit === null ? [a, b].some((f) => f.unit === "%") : [a, b].some((f) => f.unit === c.unit);
        if (worked && factors(a, b) && makes(a, b, c)) return unmade(now, z.at, null, [a, b, c], [x, y, z], by);
      }
    return [];
  });
}

/** Each amount that two other figures beside it made before the save and do not now, by its place now. */
export function unmadeIn(before: readonly Place[], after: readonly Place[]): Unmade[] {
  const now = new Map(after.map((p) => [p.id, p]));
  const tables = Map.groupBy(before.filter((p) => p.cells !== undefined), (p) => p.table ?? "");
  const same = (p: Place): boolean => now.get(p.id)?.text === p.text;
  const still = new Set([...tables].flatMap(([table, rows]) => (rows.every(same) ? [table] : [])));
  const by = thousandsIn(before);
  return before.flatMap((was): Unmade[] => {
    const is = now.get(was.id);
    if (is === undefined || (was.cells !== undefined && still.has(was.table ?? ""))) return [];
    if (was.cells === undefined) return is.text === was.text ? [] : inWords(was, is, by);
    const rows = tables.get(was.table ?? "") ?? [];
    const own = is.text === was.text ? [] : inRow(was, is, rows, by);
    return own.length > 0 ? own : taxed(was, is, rows, now, by);
  });
}
