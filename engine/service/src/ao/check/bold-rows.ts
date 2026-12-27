// A new row of a table that shows bold among plain ones, as a script leaves it that made it from a copy of the total's
// row, or of the heading's, and wrote other words into it. For the tables of a Word file and of a deck.
import { cut, some, type Finding } from "./things.ts";

export interface RowCell {
  readonly text: string;
  readonly bold: boolean;
  /** The fill of its cell, where that is known. */
  readonly fill?: string;
}
type Row = readonly RowCell[];

/** Plain rows that stood in a table, at least, for one to stand out among them. */
const PLAIN = 2;
/** What a row says by itself that is bold on purpose: a total, a rest, a mean. */
const SUMS = /(?<!\p{L})(?:totals?|sub-?totals?|sums?|all|altogether|overall|net|gross|balance|remaining|rest|left|surplus|deficit|difference|average|mean|median|result|profit|loss|due|payable|gesamt\p{L}*|summe|somme|suma|totale|totaal|saldo)(?!\p{L})/iu;

const words = (r: Row): string => r.map((c) => c.text).join("|");
const filled = (r: Row): RowCell[] => r.filter((c) => c.text !== "");
const isBold = (r: Row): boolean => filled(r).length > 1 && filled(r).every((c) => c.bold);
const fillOf = (r: Row): string => r.find((c) => (c.fill ?? "") !== "")?.fill ?? "";
const said = (r: Row): string => filled(r).map((c) => c.text).join(" | ");

type Table = readonly Row[];

/** The rows of `now`, its heading's among them, that are new, bold and no total, with one that stood in that look. */
function boldIn(old: readonly Table[], now: Table): { readonly row: Row; readonly as: Row }[] {
  const [head, ...body] = now;
  if (head === undefined) return [];
  const here = new Set(now.map(words));
  const were = old.filter((t) => t.some((r) => here.has(words(r))));
  const had = new Set(were.flat().map(words));
  const stood = body.filter((r) => had.has(words(r)));
  const plain = stood.filter((r) => filled(r).length > 1 && filled(r).some((c, k) => k > 0 && !c.bold));
  // Rows that are bold by their kind, a heading of a part or a state, say nothing of a new one.
  if (plain.length < PLAIN || were.some((t) => t.slice(1).some((r) => isBold(r) && !SUMS.test(said(r))))) return [];
  const figures = (r: Row): number[] => r.flatMap((c, k) => (/\d/u.test(c.text) ? [k] : []));
  const usual = new Set(plain.flatMap(figures));
  const as = body.find((r) => isBold(r) && SUMS.test(said(r))) ?? (isBold(head) ? head : undefined);
  if (as === undefined) return [];
  return body.flatMap((row, k) => {
    // A copy has the fill too: without it, somebody set the row in bold.
    if (fillOf(as) !== "" && fillOf(row) !== fillOf(as)) return [];
    if (k === body.length - 1 || had.has(words(row)) || !isBold(row) || SUMS.test(said(row)) || words(row) === words(head)) return [];
    return usual.size > 0 && !figures(row).some((c) => usual.has(c)) ? [] : [{ row, as }];
  });
}

export function boldRows(at: string, old: readonly Table[], now: readonly Table[]): Finding[] {
  const found = now.flatMap((t) => boldIn(old, t));
  const [first] = found;
  if (first === undefined) return [];
  const one = found.length === 1;
  return [{
    key: `bold rows ${at} ${found.map(({ row }) => said(row).slice(0, 40)).join("|")}`,
    at,
    seen: `${one ? "a new table row shows" : `${found.length} new table rows show`} bold among plain ones, as "${cut(said(first.as), 40)}" does: ${some(found.map(({ row }) => `"${cut(said(row), 40)}"`))}`,
    fix: `Make ${one ? "it" : "each"} from a copy of a plain row, or take the bold off its words`,
    rank: 2,
  }];
}
