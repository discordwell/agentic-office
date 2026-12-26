// The months, years, weeks or quarters that a title names, "Dues, January to June", over a table or a chart that shows
// just these, once a save put one more in or took one out: the title names a time that the table no longer shows.
// Certain where both ends were the table's own before, and one of them is another now.
import type { Place } from "./places.ts";

type Kind = "months" | "years" | "weeks" | "quarters";
interface Run {
  readonly kind: Kind;
  readonly first: string;
  readonly last: string;
  readonly from: number;
  readonly to: number;
}
export interface OutOfReach {
  readonly place: Place;
  readonly at: number;
  readonly shows: string;
  readonly kind: Kind;
  readonly isChart: boolean;
  readonly was: Run;
  readonly now: Run;
}

const MONTHS = "jan feb mar apr may jun jul aug sep oct nov dec".split(" ");
const MONTH = "jan(?:uary)?|feb(?:ruary)?|mar(?:ch)?|apr(?:il)?|may|june?|july?|aug(?:ust)?|sept?(?:ember)?|oct(?:ober)?|nov(?:ember)?|dec(?:ember)?";
const monthOf = (word: string): number => MONTHS.indexOf(word.slice(0, 3).toLowerCase());
const YEAR = "(?:19|20)\\d\\d";
const LABELS: readonly (readonly [kind: Kind, is: RegExp, n: (m: RegExpExecArray) => number])[] = [
  ["months", new RegExp(`^(${MONTH})\\.?(?:[ ’'-]*(?:${YEAR}|\\d\\d))?$`, "iu"), (m) => monthOf(m[1] ?? "")],
  ["years", new RegExp(`^(${YEAR})$`, "u"), (m) => Number(m[1])],
  ["weeks", /^(?:week|wk|w) ?(\d{1,2})$/iu, (m) => Number(m[1])],
  ["quarters", new RegExp(`^(?:q|quarter )([1-4])(?:[ ’'-]*(?:${YEAR}|\\d\\d))?$`, "iu"), (m) => Number(m[1])],
];
const TO = "(?: ?[–—-] ?| to | until | through )";
const NAMED: readonly (readonly [kind: Kind, is: RegExp, n: (word: string) => number])[] = [
  ["months", new RegExp(`(?<!\\p{L})(${MONTH})\\.?(?: ${YEAR})?${TO}(${MONTH})(?!\\p{L})`, "giu"), monthOf],
  ["years", new RegExp(`(?<![\\p{L}\\d.,/–—-])(${YEAR})${TO}(${YEAR})(?![\\d/–—-])`, "giu"), Number],
  ["weeks", new RegExp(`(?<!\\p{L})weeks? (\\d{1,2})${TO}(?:week )?(\\d{1,2})(?!\\d)`, "giu"), Number],
  ["quarters", new RegExp(`(?<!\\p{L})q(?:uarters? )?([1-4])${TO}(?:q|quarter )?([1-4])(?!\\d)`, "giu"), Number],
];
/** Labels in a row from which on they are what a table runs over. */
const LEAST = 3;
/** Words of a line over a table that is still a title. */
const TITLE = 16;

/** The one run of months or years among labels, each the next after the one before; null where there is none, or two. */
function runOf(labels: readonly string[]): Run | null {
  for (const [kind, is, n] of LABELS) {
    const read = labels.flatMap((l, k) => { const m = is.exec(l.trim()); return m === null ? [] : [{ k, l: l.trim(), n: n(m) }]; });
    if (read.length < LEAST) continue;
    const follows = read.every((x, i) => { const p = read[i - 1]; return p === undefined || (x.k === p.k + 1 && (x.n === p.n + 1 || (kind === "months" && x.n === (p.n + 1) % 12) || (kind === "quarters" && x.n === (p.n % 4) + 1))); });
    const [a, b] = [read[0], read.at(-1)];
    return !follows || a === undefined || b === undefined ? null : { kind, first: a.l, last: b.l, from: a.n, to: b.n };
  }
  return null;
}

/** What names a table or a chart across a save, what it runs over, and the titles that stand by it. */
interface Shown {
  readonly id: string;
  readonly isChart: boolean;
  readonly run: Run;
  readonly titles: readonly Place[];
}

/** A sheet's name and its title cells, where the places are a workbook's: "sheet 1 1 1". */
const sheetOf = (id: string): string | null => /^sheet \d+/u.exec(id)?.[0] ?? null;

function shownIn(places: readonly Place[], rows: readonly Place[]): Shown[] {
  const isShort = (p: Place | undefined): p is Place => p !== undefined && p.cells === undefined && p.text.split(/\s+/u).length <= TITLE;
  const tables = Map.groupBy(rows.filter((r) => r.cells !== undefined && r.table !== undefined && r.drawn === undefined), (r) => r.table ?? "");
  const headOver = (k: number): Place | undefined => places.slice(Math.max(0, k - 4), k).findLast((p) => p.kind === "head");
  const own = [...tables].flatMap(([table, all]): Shown[] => {
    const [first] = all;
    const across = all.map((r) => runOf(r.cells ?? [])).find((r) => r !== null);
    const run = across ?? runOf(all.map((r) => r.cells?.[0] ?? "").slice(1)) ?? runOf(all.map((r) => r.cells?.[0] ?? ""));
    if (first === undefined || run === null || run === undefined) return [];
    const sheet = sheetOf(first.id);
    if (sheet !== null) return [{ id: table, isChart: false, run, titles: places.filter((p) => p.kind === "head" && isShort(p) && p.id.startsWith(`${sheet} `)) }];
    const k = places.indexOf(first);
    const [over, under] = [places[k - 1], places[places.indexOf(all.at(-1) ?? first) + 1]];
    return [{ id: `table ${table}`, isChart: false, run, titles: [...new Set([headOver(k), over, ...(/^(?:table|tab\.)/iu.test(under?.text ?? "") ? [under] : [])])].filter(isShort) }];
  });
  const charts = places.flatMap((p, k): Shown[] => {
    const run = p.drawn === undefined ? null : runOf(p.drawn);
    if (run === null) return [];
    // A chart's slide, or the lines round it.
    const slide = places.slice(0, k).findLast((x) => x.slide !== undefined);
    return [{ id: p.id, isChart: true, run, titles: [...new Set([slide ?? headOver(k), places[k - 1], places[k + 1]])].filter(isShort) }];
  });
  return [...own, ...charts];
}

const rangesOf = (text: string): { readonly kind: Kind; readonly at: number; readonly text: string; readonly from: number; readonly to: number }[] =>
  NAMED.flatMap(([kind, is, n]) => [...text.matchAll(is)].map((m) => ({ kind, at: m.index, text: m[0], from: n(m[1] ?? ""), to: n(m[2] ?? "") })));

/** The titles whose first or last month, year, week or quarter their table or chart no longer has at that end. */
export function outOfReach(before: readonly Place[], after: readonly Place[], rows: { readonly before: readonly Place[]; readonly after: readonly Place[] }): OutOfReach[] {
  const [olds, news] = [shownIn(before, rows.before), new Map(shownIn(after, rows.after).map((s) => [s.id, s]))];
  const now = new Map(after.map((p) => [p.id, p]));
  const found = olds.flatMap((old): OutOfReach[] => {
    const own = news.get(old.id);
    if (own === undefined || own.run.kind !== old.run.kind || (own.run.from === old.run.from && own.run.to === old.run.to)) return [];
    return old.titles.flatMap((title): OutOfReach[] => {
      const place = now.get(title.id);
      if (place === undefined) return [];
      const named = rangesOf(title.text).filter((r) => r.kind === old.run.kind && r.from === old.run.from && r.to === old.run.to);
      return rangesOf(place.text)
        .filter((r) => named.some((x) => x.text === r.text) && (r.from !== own.run.from || r.to !== own.run.to))
        .map((r) => ({ place, at: r.at, shows: r.text, kind: r.kind, isChart: own.isChart, was: old.run, now: own.run }));
    });
  });
  return [...new Map(found.map((f) => [`${f.place.id} ${f.at}`, f])).values()];
}
