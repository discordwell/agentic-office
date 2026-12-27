// Totals over cells that give more than a bare figure: lengths of time ("1 h 20", "0:45", "2 hours" over minutes),
// money in thousands and millions, a figure with its unit run on to it or with a note behind it. Each such cell of a
// column is read in one measure, and the total held against its rows as any other is.
import { digitsLike, stem, thousandsIn } from "./figures.ts";
import type { Place } from "./places.ts";
import { amount, LIST, rowsOf, unsummedIn, type Unsummed } from "./sums.ts";

interface Measure {
  readonly n: number;
  /** What the last digit is worth, by which a total may be rounded. */
  readonly step: number;
  /** The same cell with another value. */
  readonly like: (n: number, by: string) => string;
}
type Reader = (cell: string) => Measure | null;

const two = (n: number): string => String(n).padStart(2, "0");
const [HOUR, HOURS, MINUTES] = [60, String.raw`(?:hours?|hrs?|h|std\.?|stunden?|heures?|horas?|ore|uur)`, String.raw`(?:minutes?|mins?|min\.|m|minuten|minutos?|minuti)`];
const CLOCK = /^(?<h>\d{1,3}):(?<m>[0-5]\d)$/u;
const SPAN = new RegExp(String.raw`^(?:(?<h>\d{1,3}(?:[.,]\d+)?|an|one) ?(?<hours>${HOURS})(?<and>,? (?:and )?|(?=\d))?)?(?:(?<m>\d{1,3})(?<minutes> ?${MINUTES})?)?$`, "iu");

const clock: Reader = (cell) => {
  const g = CLOCK.exec(cell)?.groups;
  return g === undefined ? null : { n: Number(g["h"]) * HOUR + Number(g["m"]), step: 0, like: (n) => `${Math.floor(n / HOUR)}:${two(n % HOUR)}` };
};
const span: Reader = (cell) => {
  const { h, hours, m, minutes, and = " " } = SPAN.exec(cell)?.groups ?? {};
  if (h === undefined && minutes === undefined) return null;
  const n = (h === undefined ? 0 : /^\p{L}/u.test(h) ? 1 : Number(h.replace(",", "."))) * HOUR + Number(m ?? 0);
  const like = (to: number): string => {
    if (h === undefined) return `${to}${minutes ?? ""}`;
    const [whole, rest] = [Math.floor(to / HOUR), to % HOUR];
    const word = /^hours?$/iu.test(hours ?? "") ? `hour${whole === 1 ? "" : "s"}` : (hours ?? "h");
    return `${whole} ${word}${m !== undefined ? `${and}${m.length > 1 ? two(rest) : rest}${minutes ?? ""}` : rest === 0 ? "" : /^hour/iu.test(word) ? ` ${rest} minutes` : ` ${rest} min`}`;
  };
  return { n, step: 0, like };
};

const SCALE: readonly (readonly [RegExp, number])[] = [
  [/^(?:k|thousand|tsd\.?|tys\.?)$/iu, 1e3],
  [/^(?:m|mn|mio\.?|mln|millions?)$/iu, 1e6],
  [/^(?:bn|billions?|mrd\.?|mld)$/iu, 1e9],
];
/** A figure, what is written before it, and the words or signs after it. */
const FIGURE = /^(?<lead>\D{0,12}?)(?<figure>\d(?:[\d.,\u00A0\u202F ]*\d)?)(?<rest>\D*)$/u;
const ABOUT = /^(?:(?:about|approx\.?|approximately|around|circa|ca\.?|c\.|some|~|≈|etwa|rund|environ|env\.)\s*)?(?<sign>[-–−]?\s?[£$€]?\s?|(?:gbp|usd|eur|chf|nok|sek|dkk)\s)$/iu;
const partsOf = (cell: string): { lead: string; figure: string; rest: string; n: number } | null => {
  const { lead = "", figure = "", rest = "" } = FIGURE.exec(cell)?.groups ?? {};
  const n = figure === "" || !ABOUT.test(lead) ? null : amount(figure);
  return n === null ? null : { lead, figure, rest, n: /[-–−]/u.test(lead) ? -n : n };
};
const decimals = (figure: string): number => /[.,](\d{1,2})$/u.exec(figure)?.[1]?.length ?? 0;
const scaled: Reader = (cell) => {
  const parts = partsOf(cell);
  if (parts === null) return null;
  const { lead, figure, rest, n } = parts;
  const by = rest.trim() === "" ? 1 : SCALE.find(([word]) => word.test(rest.trim()))?.[1];
  if (by === undefined) return null;
  return { n: n * by, step: by / 10 ** decimals(figure), like: (to, thousands) => `${lead}${digitsLike(String(Number((to / by).toFixed(3))), figure, thousands)}${rest}` };
};
/** A figure with the words `noun` behind it, or with a note in brackets, or with no more than its unit before it. */
const nounOf = (rest: string): string => stem(rest.replace(/\([^()]*\)\s*$/u, "").replace(/[*†‡]+\s*$/u, "").trim());
const counted =
  (noun: string): Reader =>
  (cell) => {
    const parts = partsOf(cell);
    if (parts === null || (nounOf(parts.rest) !== noun && nounOf(parts.rest) !== "")) return null;
    const { lead, figure, rest, n } = parts;
    return { n, step: 0, like: (to, thousands) => `${lead}${digitsLike(String(Math.round(to * 100) / 100), figure, thousands)}${rest}` };
  };

/** How the cells of a column are read: by the one reader that reads the most, where they are not bare figures all. */
function readerOf(cells: readonly string[]): Reader | null {
  if (cells.length < 3 || cells.every((c) => amount(c) !== null && !/\p{L}/u.test(c))) return null;
  const nouns = Map.groupBy(cells.flatMap((c) => partsOf(c)?.rest ?? []).map(nounOf).filter((w) => w !== ""), (w) => w);
  const [noun = ""] = [...nouns].toSorted(([, a], [, b]) => b.length - a.length)[0] ?? [];
  const all = [clock, span, scaled, ...(/^[^\d%]{0,24}$/u.test(noun) ? [counted(noun)] : [])].map((read) => ({ read, count: cells.filter((c) => read(c) !== null).length }));
  const best = all.reduce((a, b) => (b.count > a.count ? b : a));
  return best.count < 3 ? null : best.read;
}

/** The totals of such columns that gave the sum of their rows and no longer do. */
export function measuredUnsummed(before: readonly Place[], after: readonly Place[]): Unsummed[] {
  const now = rowsOf(after);
  const by = thousandsIn(before);
  return [...rowsOf(before)].flatMap(([table, was]): Unsummed[] => {
    const is = now.get(table);
    if (is === undefined || was.length < 3 || was.length > LIST || was[0]?.ats !== undefined || is.map((r) => r.text).join("\n") === was.map((r) => r.text).join("\n")) return [];
    const readers = Array.from({ length: Math.max(...was.map((r) => r.cells?.length ?? 0)) }, (_, k) => (k === 0 ? null : readerOf(was.map((r) => (r.cells?.[k] ?? "").trim()).filter((c) => /\d/u.test(c)))));
    if (readers.every((r) => r === null)) return [];
    const plain = (rows: readonly Place[]): Place[] =>
      rows.map((r) => ({ ...r, cells: (r.cells ?? []).map((c, k) => (k === 0 || c.trim() === "" ? c : readers[k] == null ? c.replace(/\d/gu, "x") : String(readers[k](c.trim())?.n ?? "x"))) }));
    const old = new Map(is.map((r) => [r.id, r]));
    return unsummedIn(plain(was), plain(is)).flatMap((u): Unsummed[] => {
      const place = old.get(u.place.id);
      const cell = (place?.cells?.[u.column] ?? "").trim();
      const shown = readers[u.column]?.(cell) ?? null;
      const adds = Number(u.adds.replace(/[^\d.-]/gu, ""));
      if (place === undefined || shown === null || Math.abs(adds - shown.n) < shown.step / 2) return [];
      const same = (r: Place): Place => old.get(r.id) ?? r;
      return [{ ...u, place, shows: cell, adds: shown.like(adds, by()), rows: [same(u.rows[0]), same(u.rows[1])], figures: u.figures.length === 0 ? [] : [cell, ...is.filter((r) => r.id !== place.id && was.find((w) => w.id === r.id)?.cells?.[u.column] !== r.cells?.[u.column]).map((r) => r.cells?.[u.column] ?? "")] }];
    });
  });
}
