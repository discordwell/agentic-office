// A text that stands in two languages, side by side in a table or one under the other, and gives another day, time or
// amount in the one than in the other since a save changed one of them. Certain, since both gave the same before.
import { languageOfWords } from "../../core/index.ts";
import { datesIn } from "./dates.ts";
import type { Place } from "./places.ts";

export interface TonguesApart {
  /** The text that was left, or went another way, and its column where it is a cell. */
  readonly place: Place;
  readonly column: number | null;
  readonly shows: string;
  readonly tongue: string;
  /** The other one: its language, and what it gives now. */
  readonly beside: string;
  readonly gives: string;
}

const NAMES: Readonly<Record<string, string>> = { en: "English", es: "Spanish", pt: "Portuguese", fr: "French", it: "Italian", de: "German", nl: "Dutch", sv: "Swedish", da: "Danish", nb: "Norwegian", pl: "Polish", cy: "Welsh" };
const WELSH = /(?<!\p{L})(?:y|yr|yn|ac|ar|ei|eu|mae|maen|gan|gyda|bydd|neu|wedi|bod|cael|dydd|ddydd|hwn|hon)(?!\p{L})/giu;
/** Small words from which on they tell a line's language. */
const [LINE, COLUMN] = [2, 3];
function tongueOf(text: string, least: number): string | null {
  const welsh = new Set((text.match(WELSH) ?? []).map((w) => w.toLowerCase()));
  return welsh.size >= least + 1 ? "cy" : languageOfWords(text, least);
}

interface Value {
  readonly text: string;
  readonly at: number;
  readonly is: string;
}
const NUMBER = /\d+(?:[.,:\u00a0\u202f ’']\d{3}(?!\d))*(?:[.,:h]\d{1,2}(?!\d))?/gu;
const MONTHS = ["ionawr", "chwefror", "mawrth", "ebrill", "mai", "mehefin", "gorffennaf", "awst", "medi", "hydref", "tachwedd", "rhagfyr"];
const WELSH_DAY = new RegExp(`(?<!\\d)(\\d{1,2})(?:af|ain|fed|ydd|eg)? (?:o )?(${MONTHS.join("|")})(?: (\\d{4}))?(?![\\p{L}\\d])`, "giu");
/** The days of a text; those with a Welsh month are read here alone. */
function daysIn(text: string): Value[] {
  const own = datesIn(text).map((d) => ({ text: d.text, at: d.at, is: `day ${d.days[0]?.y ?? ""}-${d.days[0]?.m ?? ""}-${d.days[0]?.d ?? ""}` }));
  const welsh = [...text.matchAll(WELSH_DAY)].map((m) => ({ text: m[0], at: m.index, is: `day ${m[3] ?? ""}-${MONTHS.indexOf((m[2] ?? "").toLowerCase()) + 1}-${Number(m[1])}` }));
  return [...own, ...welsh.filter((w) => !own.some((o) => o.at < w.at + w.text.length && w.at < o.at + o.text.length))];
}
const TIME = /(?<![\d.,:])(?<h>[01]?\d|2[0-4])(?:(?:[:.]| ?h ?)(?<m>[0-5]\d)(?!\d)(?: ?(?<ap>[ap])\.?m(?!\p{L}))?| ?(?:(?<only>[ap])\.?m|uhr|h|heures?|o[’']clock|yr hwyr)(?!\p{L}))/giu;
/** Times by the clock of 24 hours: "7 pm", "19 Uhr", "19 h 00". */
const timesIn = (text: string): Value[] =>
  [...text.matchAll(TIME)].map((m) => {
    const { h = "", m: minutes = "00", ap, only } = m.groups ?? {};
    const half = (ap ?? only ?? "").toLowerCase();
    return { text: m[0], at: m.index, is: `${(Number(h) % (half === "" ? 24 : 12)) + (half === "p" ? 12 : 0)}${minutes}` };
  });
const without = (text: string, values: readonly Value[]): string => values.reduce((t, v) => t.slice(0, v.at) + " ".repeat(v.text.length) + t.slice(v.at + v.text.length), text);
/** The days, times and numbers of a text, each in a form that no language changes: "1,200.50" and "1 200,50", "14:30" and "14h30". */
function valuesIn(text: string): Value[] {
  const days = daysIn(text);
  const times = timesIn(without(text, days));
  const rest = without(text, [...days, ...times]);
  return [
    ...days,
    ...times,
    ...[...rest.matchAll(NUMBER)].map((m) => ({ text: m[0], at: m.index, is: m[0].replace(/\D/gu, "") })),
  ].toSorted((a, b) => a.at - b.at);
}
const signed = (values: readonly Value[]): string => values.map((v) => v.is).toSorted().join(" ");
/** Those that the other has not. */
function onlyIn(own: readonly Value[], other: readonly Value[]): Value[] {
  const left = other.map((v) => v.is);
  return own.filter((v) => {
    const k = left.indexOf(v.is);
    if (k >= 0) left.splice(k, 1);
    return k < 0;
  });
}

interface Text {
  readonly place: Place;
  readonly column: number | null;
  readonly text: string;
}
/** The two texts said the same and do not now; told of the one that the save left, or of the later one. */
function parted(was: readonly [string, string], now: readonly [Text, Text], tongues: readonly [string, string]): TonguesApart[] {
  const [a, b] = [valuesIn(now[0].text), valuesIn(now[1].text)];
  if (signed(a) === signed(b) || a.length !== b.length) return [];
  const stale = now[0].text === was[0] ? 0 : 1;
  const [own, other] = stale === 0 ? [a, b] : [b, a];
  const [shows, gives] = [onlyIn(own, other), onlyIn(other, own)];
  const [first] = shows;
  if (first === undefined || gives.length !== shows.length) return [];
  const { place, column } = now[stale];
  return [{ place, column, shows: first.text, tongue: NAMES[tongues[stale]] ?? "", beside: NAMES[tongues[1 - stale] ?? ""] ?? "", gives: gives.map((v) => `"${v.text}"`).join(" and ") }];
}

/** Rows whose cells say one thing in two languages. */
function inRows(before: readonly Place[], now: ReadonlyMap<string, Place>): TonguesApart[] {
  const tables = Map.groupBy(before.filter((p) => p.cells !== undefined && p.table !== undefined && p.drawn === undefined && p.computed !== true), (p) => p.table ?? "");
  return [...tables.values()].flatMap((rows) => {
    const width = Math.max(...rows.map((r) => r.cells?.length ?? 0));
    if (width < 2 || width > 12) return [];
    const tongues = Array.from({ length: width }, (_, k) => tongueOf(rows.map((r) => r.cells?.[k] ?? "").join(" . "), COLUMN));
    return tongues.flatMap((a, i) => tongues.flatMap((b, j): TonguesApart[] => {
      if (j <= i || a === null || b === null || a === b) return [];
      const both = rows.filter((r) => valuesIn(r.cells?.[i] ?? "").length > 0 && valuesIn(r.cells?.[j] ?? "").length > 0);
      return both.flatMap((r) => {
        const is = now.get(r.id);
        const [x, y] = [r.cells?.[i] ?? "", r.cells?.[j] ?? ""];
        const cells = is?.cells;
        if (is === undefined || cells === undefined || cells.length !== r.cells?.length || is.text === r.text || signed(valuesIn(x)) !== signed(valuesIn(y))) return [];
        return parted([x, y], [{ place: is, column: i, text: cells[i] ?? "" }, { place: is, column: j, text: cells[j] ?? "" }], [a, b]);
      });
    }));
  });
}

/** Digits of what two lines both give from which on it is no chance that they do. */
const TELLING = 4;
/** Lines that say one thing in two languages: the nearest one in another that gave the same days and numbers. */
function inLines(before: readonly Place[], now: ReadonlyMap<string, Place>): TonguesApart[] {
  const lines = before.filter((p) => p.cells === undefined && p.kind !== "unseen" && /\d/u.test(p.text)).map((place, k) => ({ place, k, values: valuesIn(place.text), tongue: tongueOf(place.text, LINE) }));
  const by = Map.groupBy(lines, (l) => signed(l.values));
  const done = new Set<string>();
  return lines.flatMap((l): TonguesApart[] => {
    const is = now.get(l.place.id);
    if (is === undefined || is.text === l.place.text || l.tongue === null || signed(l.values).replace(/\D/gu, "").length < TELLING) return [];
    const [other] = (by.get(signed(l.values)) ?? []).filter((o) => o.tongue !== null && o.tongue !== l.tongue).toSorted((a, b) => Math.abs(a.k - l.k) - Math.abs(b.k - l.k));
    const its = other === undefined ? undefined : now.get(other.place.id);
    if (other === undefined || its === undefined || done.has(other.place.id)) return [];
    done.add(l.place.id);
    const [a, b] = other.k < l.k ? [other, l] : [l, other];
    const [x, y] = other.k < l.k ? [its, is] : [is, its];
    return parted([a.place.text, b.place.text], [{ place: x, column: null, text: x.text }, { place: y, column: null, text: y.text }], [a.tongue ?? "", b.tongue ?? ""]);
  });
}

export function tonguesApart(before: readonly Place[], after: readonly Place[], rows: { readonly before: readonly Place[]; readonly after: readonly Place[] }): TonguesApart[] {
  const by = (all: readonly Place[]): Map<string, Place> => new Map(all.map((p) => [p.id, p]));
  // The single cells of a workbook are its rows' own.
  return [...inRows(rows.before, by(rows.after)), ...(rows.before === before ? inLines(before, by(after)) : [])];
}
