// A typed average, highest, lowest or number of the figures over it in a table, once a save changed one of these and not
// the other. Certain, since it was right before; three figures at least, as fewer come to it by chance.
import { digitsLike, thousandsIn } from "./figures.ts";
import type { Unsaid } from "./own-words.ts";
import type { Place } from "./places.ts";
import { figureOf } from "./products.ts";
import { rowsOf } from "./sums.ts";

const FEW = 3;
const middle = (ns: readonly number[]): number => {
  const s = ns.toSorted((a, b) => a - b);
  const k = s.length >> 1;
  return s.length % 2 === 1 ? (s[k] ?? 0) : ((s[k - 1] ?? 0) + (s[k] ?? 0)) / 2;
};
interface Stat {
  readonly label: RegExp;
  readonly said: string;
  readonly of: (ns: readonly number[]) => number;
  /** An end of the list, which a figure can be by chance. */
  readonly isEnd?: true;
}
const STATS: readonly Stat[] = [
  { label: /^(?:the )?(?:averages?|avg\.?|mean|durchschnitt|mittelwert|moyenne|media|promedio|gemiddelde?|średnia|snitt|gennemsnit|gjennomsnitt)(?!\p{L})/iu, said: "the average", of: (ns) => ns.reduce((a, b) => a + b, 0) / ns.length },
  { label: /^(?:the )?(?:highest|maximum|max\.?|largest|biggest|höchst\p{L}*|máximo|massimo)(?!\p{L})/iu, said: "the highest", of: (ns) => Math.max(...ns), isEnd: true },
  { label: /^(?:the )?(?:lowest|minimum|min\.?|smallest|least|niedrigst\p{L}*|mínimo|minimo)(?!\p{L})/iu, said: "the lowest", of: (ns) => Math.min(...ns), isEnd: true },
  { label: /^(?:the )?(?:median|médiane|mediana)(?!\p{L})/iu, said: "the median", of: middle },
];
const COUNT = /^(?:the )?(?:number of|count of|no\.? of|how many|anzahl|nombre de|número de)(?!\p{L})/iu;
/** "Maximum | 10" may be the marks one can get, or the most a boat may carry. */
const MAY_BE_SET = /^(?:the )?(?:max|min|máx|mín|mass|largest|biggest|least)/iu;
/** Any row that sums others up: no figure of the list. */
const OF_ALL = /^(?:the )?(?:(?:grand |sub-?)?totals?|sum|in all|range)(?!\p{L})/iu;

const labelOf = (p: Place): string => (p.cells?.[0] ?? "").trim();
const statOf = (p: Place): Stat | undefined => STATS.find((s) => s.label.test(labelOf(p)));
const isOfAll = (p: Place): boolean => statOf(p) !== undefined || OF_ALL.test(labelOf(p)) || COUNT.test(labelOf(p));
const decimals = (text: string): number => /[.,](\d{1,2})\D*$/u.exec(text)?.[1]?.length ?? 0;

const fits = (stat: Stat, all: readonly Above[], text: string, n: number): boolean => Math.abs(stat.of(all.map((a) => a.n)) - n) <= 0.5 * 10 ** -decimals(text) + 1e-9;
/** Whether every figure of the row is what its label says; one that may be a rule stands with another such row besides. */
function isEndRow(rows: readonly Place[], r: number, stat: Stat): boolean {
  const own = (rows[r]?.cells ?? []).flatMap((c, k) => {
    const f = k === 0 ? null : figureOf(c);
    return f === null ? [] : [{ k, text: c, n: Number(f.n) }];
  });
  const others = rows.filter((p, i) => i !== r && Math.abs(i - r) < STATS.length && statOf(p) !== undefined && statOf(p) !== stat);
  return own.every((o) => fits(stat, above(rows, r, o.k), o.text, o.n)) && (!MAY_BE_SET.test(labelOf(rows[r] as Place)) || others.length > 0);
}

interface Above {
  readonly n: number;
  readonly text: string;
  readonly id: string;
}
/** The figures of a column over a row, up to the first cell with words; null where one of them is no single figure. */
function above(rows: readonly Place[], r: number, k: number): Above[] {
  const out: Above[] = [];
  for (let i = r - 1; i >= 0; i--) {
    const row = rows[i];
    if (row === undefined || isOfAll(row)) {
      if (out.length === 0) continue;
      break;
    }
    const cell = (row.cells?.[k] ?? "").trim();
    if (cell === "") continue;
    const f = figureOf(cell);
    if (f === null) break;
    out.push({ n: Number(f.n) * (/^\s*[(–−-]/u.test(cell) ? -1 : 1), text: cell, id: row.id });
  }
  return out;
}

function counted(rows: readonly Place[], r: number): number {
  const own = rows.slice(0, r).filter((p) => !isOfAll(p) && labelOf(p) !== "");
  return own.length;
}

export function unstatIn(before: readonly Place[], after: readonly Place[]): Unsaid[] {
  const now = rowsOf(after);
  const by = thousandsIn(before);
  return [...rowsOf(before)].flatMap(([table, was]): Unsaid[] => {
    const is = now.get(table);
    if (is === undefined || is.map((r) => r.text).join("\n") === was.map((r) => r.text).join("\n")) return [];
    return was.flatMap((old, r): Unsaid[] => {
      const at = is.findIndex((p) => p.id === old.id);
      const place = is[at];
      if (place === undefined || place.cells?.length !== old.cells?.length) return [];
      if (COUNT.test(labelOf(old))) {
        // The first row heads the others, or is one of them.
        const cell = (old.cells ?? []).slice(1).find((c) => c.trim() !== "")?.trim() ?? "";
        const k = (old.cells ?? []).findIndex((c, i) => i > 0 && c.trim() === cell);
        const [had, has] = [counted(was, r), counted(is, at)];
        const heads = had - Number(cell);
        const shows = (place.cells?.[k] ?? "").trim();
        if (!/^\d+$/u.test(cell) || Number(cell) < FEW || ![0, 1].includes(heads) || !/^\d+$/u.test(shows) || Number(shows) === has - heads || (Number(shows) === Number(cell) && had === has)) return [];
        return [{ place, at: place.text.lastIndexOf(shows), shows, was: "the number of the rows above it", now: `there are ${has - heads} now`, figures: [shows] }];
      }
      const stat = statOf(old);
      if (stat === undefined || (stat.isEnd === true && !isEndRow(was, r, stat))) return [];
      return (old.cells ?? []).flatMap((cell, k): Unsaid[] => {
        const [f, shown] = [figureOf(cell), (place.cells?.[k] ?? "").trim()];
        const g = figureOf(shown);
        if (k === 0 || f === null || g === null || old.formulas?.has(k) === true) return [];
        const [olds, news] = [above(was, r, k), above(is, at, k)];
        if (olds.length < FEW || news.length < 2 || new Set(olds.map((a) => a.n)).size < 2 || !fits(stat, olds, cell, Number(f.n)) || fits(stat, news, shown, Number(g.n))) return [];
        const had = new Map(olds.map((a) => [a.id, a.text]));
        const makes = stat.of(news.map((a) => a.n));
        const start = (place.cells ?? []).slice(0, k).reduce((n, c) => n + c.length + 3, 0);
        return [{ place, at: start, shows: shown, was: `${stat.said} of the ${olds.length} figures over it`, now: `that is ${digitsLike(String(Number(makes.toFixed(decimals(shown)))), shown, by())} now`, figures: [shown, ...news.filter((a) => had.get(a.id) !== a.text).map((a) => a.text)] }];
      });
    });
  });
}
