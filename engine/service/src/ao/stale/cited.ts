// A sentence that names a row of a table, or a bar of a chart, and gives its figure, "the Gig paid £980", once a save
// gave that row another figure: the file says two things of one boat. Sure enough to tell where the words name the row
// and the figure was the row's own before; not where they speak of a day, a plan or what was so once.
import { datesIn } from "./dates.ts";
import { figuresIn, sameFigure, stem, telling, worthOf, type FigureIn } from "./figures.ts";
import { sentenceAt, type Place } from "./places.ts";
import { APART, inQuotes, tellsPast } from "./standing.ts";
import { turnedIn } from "./table-columns.ts";

export interface Cited {
  readonly place: Place;
  readonly at: number;
  readonly shows: string;
  /** The row's or the bar's name, what stands over the figure, and what the row says there now. */
  readonly row: string;
  readonly under: string;
  readonly now: string;
  readonly isChart: boolean;
}

/** Words by which a figure need not be the table's as it is now. */
const ONCE =
  /(?<!\p{L})(?:budget\p{L}*|plan\p{L}*|target\p{L}*|limit|forecast\p{L}*|estimate\p{L}*|approved|agreed|signed|as (?:at|of)|at the (?:time|end|start)|then|when|once|last|before|former\p{L}*|previous\p{L}*|original\p{L}*|earlier|instead|until|used to|no longer|compared|against)(?!\p{L})|(?<!\p{L})(?:from|than|not)(?= [£$€\d])/iu;
const TOTAL = /(?<!\p{L})(?:total|totals|sum|all|other|others|average|mean)(?!\p{L})/iu;

/** Words that a number is the name of: "at level 2". */
const NAMES = /(?<!\p{L})(?:level|grade|class|type|stage|phase|step|version|group|tier|zone|part|no\.?|number|page|table|figure|section|chapter|clause|item|week|day|berth|gate|shed|bed|row|priority)[ \u00a0]$/iu;

/** Digits from which on no two rows have one figure by chance. */
const LONG = 4;

/** Words of a line that says what the figure beside it is. */
const CARD = 8;

/** One figure of a row that is another now. */
interface Moved {
  readonly row: string;
  readonly under: string;
  readonly was: FigureIn;
  readonly now: string;
  readonly isChart: boolean;
}

const only = (cell: string | undefined): FigureIn | null => {
  const all = figuresIn(cell ?? "");
  return all.length === 1 && !/\p{L}{3}/u.test(cell ?? "") ? (all[0] ?? null) : null;
};
const isName = (label: string): boolean => /\p{L}{3}/u.test(label) && label.length <= 60 && !TOTAL.test(label) && datesIn(label).length === 0;

function movedIn(before: readonly Place[], after: readonly Place[]): Moved[] {
  const now = new Map(after.map((p) => [p.id, p]));
  const heads = new Map<string, readonly string[]>();
  for (const p of before) if (p.cells !== undefined && p.table !== undefined && p.drawn === undefined && !heads.has(p.table)) heads.set(p.table, p.cells);
  const columns = Map.groupBy(after.filter((p) => p.cells !== undefined && p.drawn === undefined), (p) => p.table ?? "");
  const names = Map.groupBy(before.filter((p) => p.cells !== undefined && p.drawn === undefined), (p) => `${p.table ?? ""}|${(p.cells?.[0] ?? "").trim()}`);
  const isTurned = turnedIn(before, after);
  return before.flatMap((was): Moved[] => {
    const is = now.get(was.id);
    if (was.cells === undefined || is?.cells === undefined || is.text === was.text || is.cells.length !== was.cells.length) return [];
    const at = (k: number): readonly [string, string] => (was.drawn === undefined ? [(was.cells?.[0] ?? "").trim(), (heads.get(was.table ?? "")?.[k] ?? "").trim()] : [was.drawn[k - 1] ?? "", (was.cells?.[0] ?? "").trim()]);
    if (was.drawn === undefined && ((names.get(`${was.table ?? ""}|${(was.cells[0] ?? "").trim()}`)?.length ?? 0) !== 1 || (is.cells[0] ?? "") !== was.cells[0])) return [];
    if (was.drawn !== undefined && was.drawn.join("|") !== is.drawn?.join("|")) return [];
    return was.cells.flatMap((c, k): Moved[] => {
      const [old, own] = [only(c), only(is.cells?.[k])];
      const [row, under] = at(k);
      if (k === 0 || old === null || own === null || old.n === own.n || !isName(row) || isTurned(was, is, k)) return [];
      // The same figure in the row or its column yet: the words may give that one.
      if (is.cells?.some((x) => only(x)?.n === old.n) === true || (columns.get(is.table ?? "") ?? []).some((p) => only(p.cells?.[k])?.n === old.n)) return [];
      return [{ row, under, was: old, now: (is.cells?.[k] ?? "").trim(), isChart: was.drawn !== undefined }];
    });
  });
}

const escaped = (t: string): string => t.replace(/[.*+?^${}()|[\]\\]/gu, "\\$&").replace(/\s+/gu, "\\s+");
const named = (sentence: string, name: string): boolean => new RegExp(`(?<![\\p{L}\\p{N}])${escaped(name)}(?![\\p{L}\\p{N}])`, "iu").test(sentence);

const YEAR = /(?<![\p{L}\d.,])(?:19|20)\d\d(?![\p{L}\d]|[.,]\d)/gu;
const yearsIn = (text: string): string[] => [...text.matchAll(YEAR)].map((m) => m[0]);
/** The years that a title, or any other line, gave before and has another for now: a sentence on one of them, "in 2030", is not of the table as it was taken on. */
function oldYears(before: readonly Place[], now: ReadonlyMap<string, Place>): ReadonlySet<string> {
  return new Set(before.flatMap((p) => {
    const text = now.get(p.id)?.text ?? p.text;
    const is = text === p.text ? [] : yearsIn(text);
    return is.length === 0 ? [] : yearsIn(p.text).filter((y) => !is.includes(y));
  }));
}

/** The sentences that name a row and give the figure it had. */
export function citedIn(before: readonly Place[], after: readonly Place[], rows: { readonly before: readonly Place[]; readonly after: readonly Place[] }): Cited[] {
  const moved = [...movedIn(rows.before, rows.after), ...(rows.before === before ? [] : movedIn(before.filter((p) => p.drawn !== undefined), after))];
  if (moved.length === 0) return [];
  const had = new Map(before.map((p) => [p.id, p]));
  let old: ReadonlySet<string> | null = null;
  const isOld = (year: string): boolean => (old ??= oldYears(before, new Map(after.map((p) => [p.id, p])))).has(year);
  // Rows that have such a figure now: the words may name one of these, and a long figure is that row's by itself.
  const own = (sentence: string, n: string): boolean =>
    [...rows.after, ...after].some((p) => p.cells !== undefined && p.drawn === undefined && p.cells.some((c) => only(c)?.n === n) && (n.replace(/\D/gu, "").length >= LONG || (isName((p.cells[0] ?? "").trim()) && named(sentence, (p.cells[0] ?? "").trim()))));
  /** What stands right over or under a figure that stands alone, as the words of a card on a slide do. */
  const beside = (place: Place, k: number): string =>
    [after[k - 1], after[k + 1]].flatMap((p) => (p === undefined || p.cells !== undefined || p.at.replace(/ line .*$/u, "") !== place.at.replace(/ line .*$/u, "") || /\d/u.test(p.text) || p.text.split(/\s+/u).length > CARD ? [] : [p.text])).join(" ");
  return after.flatMap((place, k): Cited[] => {
    const was = had.get(place.id);
    if (was === undefined || was.text !== place.text || place.kind === "row" || place.kind === "unseen" || place.kind === "running" || place.cells !== undefined || place.computed === true) return [];
    return figuresIn(place.text).flatMap((f): Cited[] => {
      const sentence = f.text === place.text.trim() ? beside(place, k) : sentenceAt(place.text, f.at);
      const hits = moved.filter((m) => (f.n === m.was.n || sameFigure(f, m.was)) && (f.unit === m.was.unit || m.was.unit === null || f.unit === null) && named(sentence, m.row));
      const [hit] = hits;
      if (hit === undefined || new Set(hits.map((h) => h.now)).size !== 1 || ONCE.test(sentence) || tellsPast(hit.under, sentence) || APART.test(place.text.slice(f.at + f.text.length)) || inQuotes(place.text, f.at)) return [];
      // "The grade 1 boats" beside the column "Grade 1 boats", "7.2" as a clause's number, and "at level 2".
      if (named(`${hit.row} ${hit.under}`, f.text) || (f.unit === null && (place.text.slice(0, f.at).trim() === "" || NAMES.test(place.text.slice(0, f.at))))) return [];
      const words = new Set((sentence.match(/\p{L}{3,}/gu) ?? []).map((w) => stem(w).slice(0, 3)));
      const isUnder = (hit.under.match(/\p{L}{3,}/gu) ?? []).some((w) => words.has(stem(w).slice(0, 3)));
      // "28" may count anything; "£980", or a figure under its column's own word, does not.
      const isAmount = f.unit !== null && f.unit !== "%" && worthOf(f).n >= 10;
      if (!telling(f) && !isAmount && !isUnder) return [];
      if (figuresIn(sentence).some((x) => x.n === only(hit.now)?.n) || own(sentence, f.n)) return [];
      if (yearsIn(sentence).some(isOld)) return [];
      // A day or a month that its column does not name is another's.
      if (datesIn(sentence).length > 0 && !(isUnder && datesIn(hit.under).length > 0)) return [];
      return [{ place, at: f.at, shows: f.text, row: hit.row, under: hit.under, now: hit.now, isChart: hit.isChart }];
    });
  });
}
