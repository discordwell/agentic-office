// A cell's figure as finely as the words of its workbook give it: a cell that holds 12.638 shows 12.6 where a sentence
// says "mean 12.64%". What the words quote is the cell all the same, and the figure in them is old once the cell moves.
import { formatKind, type CellModel, type WorkbookModel } from "../../core/sml/index.ts";
import { decimalsOf, digitsLike, digitsOf, figuresIn, stem, telling, tells, type FigureIn } from "./figures.ts";
import type { Place } from "./places.ts";

/** The value of a cell that holds a number, as a figure of the words can give it. */
export interface Exact {
  readonly n: number;
  /** Whether it is a share that shows as a percentage. */
  readonly share: boolean;
}

/** How far from a figure the words stand that say what it is of. */
const NEAR = 40;
/** What a half loses as the file keeps it: 1.005 is 1.00499999999999989. */
const HALF = 1e-9;

export function exactOf(c: CellModel, m: WorkbookModel): Exact | null {
  const v = c.formula === null ? c.input : c.cached;
  return v?.kind === "number" ? { n: v.n, share: formatKind(m.styles.xf(c.xf)?.code ?? "General") === "percent" } : null;
}

/** The digits of the value at so many decimals, its sign left out, as figures.ts gives those of a figure in words. */
const digitsAt = ({ n, share }: Exact, decimals: number): string =>
  digitsOf((Math.abs(n) * (share ? 100 : 1) * (1 + HALF)).toFixed(decimals));

const stemsOf = (text: string): string[] => (text.match(/\p{L}{3,}/gu) ?? []).filter(tells).map(stem);

interface Quote {
  readonly figure: FigureIn;
  readonly decimals: number;
  readonly near: ReadonlySet<string>;
}

/** Each figure of the words by its digits: those of three digits or more, as a shorter one is many a cell's. */
function quotesIn(said: readonly Place[]): Map<string, Quote[]> {
  const all = said.flatMap((p): Quote[] =>
    figuresIn(p.text).filter((f) => f.over === null && telling(f)).map((figure) => ({
      figure,
      decimals: decimalsOf(figure),
      near: new Set(stemsOf(`${p.text.slice(Math.max(0, figure.at - NEAR), figure.at)} ${p.text.slice(figure.at + figure.text.length).slice(0, NEAR)}`)),
    })),
  );
  return Map.groupBy(all, (q) => q.figure.n);
}

/**
 * The cells that the words give more finely than they show, each with its figure as the words have it, before and after.
 * `cells`: every figure's cell as it was; `exact`: what each holds by its id. The words round the figure name the cell's
 * row or column: among some thousand cells one has the same digits by chance.
 */
export function finerIn(
  said: readonly Place[],
  cells: readonly Place[],
  was: ReadonlyMap<string, Exact>,
  now: ReadonlyMap<string, Exact>,
): { readonly before: Place[]; readonly after: Place[] } {
  const quotes = quotesIn(said);
  const finest = [...new Set([...quotes.values()].flat().map((q) => q.decimals))];
  const [before, after]: [Place[], Place[]] = [[], []];
  for (const cell of cells) {
    const [old, own] = [was.get(cell.id), now.get(cell.id)];
    if (old === undefined || own === undefined || Math.sign(old.n) !== Math.sign(own.n)) continue;
    const about = `${cell.label ?? ""} ${cell.under ?? ""}`;
    const shown = new Set(figuresIn(cell.text).map((f) => f.n));
    const stems = new Set(stemsOf(about));
    for (const decimals of finest) {
      const n = digitsAt(old, decimals);
      const quote = shown.has(n) ? undefined : quotes.get(n)?.find((q) =>
        q.decimals === decimals && (q.figure.unit === "%") === (old.share || /%|per ?cent/iu.test(about)) && [...q.near].some((w) => stems.has(w)));
      if (quote === undefined) continue;
      const place = { ...cell, id: `${cell.id} as ${quote.figure.text}` };
      before.push({ ...place, text: quote.figure.text });
      after.push({ ...place, text: digitsLike(digitsAt(own, decimals), quote.figure.text) });
    }
  }
  return { before, after };
}
