// A chart's categories given as text, as its cells are to hold them. A chart over dates or numbers keeps them as such:
// each text is the number its old point of that text holds, else the one its number format draws so ("Sep 2026",
// "2026-09-01", "40%"). Where one of them reads as none, all are text, as an axis of names has them.
import { formatKind, generalText, renderNumber } from "../sml/index.ts";
import type { ChartPoints } from "./model.ts";

/** How far from the chart's own dates another is looked for, in days. */
const AHEAD = 3700;
const BEHIND = 3700;

type Drawn = (n: number) => string;

const drawnIn =
  (code: string | null, date1904: boolean): Drawn =>
  (n) => {
    const r = code === null || code === "General" ? null : renderNumber({ kind: "number", n }, code, date1904);
    return r !== null && "shown" in r ? r.shown.trim() : generalText(n);
  };

/** Each day near the chart's own by the text its format draws, the next one after its last before any other. */
function daysNear(numbers: readonly number[], drawn: Drawn): (text: string) => number | null {
  const [from, to] = [Math.floor(numbers.reduce((a, b) => Math.min(a, b), Infinity)), Math.floor(numbers.reduce((a, b) => Math.max(a, b), -Infinity))];
  const days = new Map<string, number>();
  const put = (n: number): void => {
    const text = drawn(n);
    if (n >= 1 && !days.has(text)) days.set(text, n);
  };
  for (let n = to + 1; n <= to + AHEAD; n++) put(n);
  for (let n = to; n >= from - BEHIND; n--) put(n);
  return (text) => days.get(text) ?? null;
}

/** The chart's own number of a text: the next of its points drawn so, as "Jan" stands in two years, else one before. */
function heldBy(held: readonly number[], drawn: Drawn): (text: string) => number | null {
  // A read of the typed tools gives a date as its serial.
  const texts = held.map((n) => [drawn(n), generalText(n)]);
  const free = new Set(held.keys());
  let last = -1;
  return (text) => {
    const same = [...free].filter((i) => texts[i]?.includes(text) === true);
    const i = same.find((k) => k > last) ?? same[0];
    if (i === undefined) return null;
    free.delete(i);
    last = i;
    return held[i] ?? null;
  };
}

/** The number that the format draws as `text`, read from its first figures: "40%" is 0.4 and "1,200 t" 1200. */
function drawnFrom(text: string, drawn: Drawn): number | null {
  const n = Number(/\d[\d,]*(?:\.\d+)?|\.\d+/u.exec(text)?.[0].replaceAll(",", "") ?? Number.NaN);
  return [n, -n, n / 100, -n / 100].find((x) => !Number.isNaN(x) && drawn(x) === text) ?? null;
}

const plain = (text: string): number | null => {
  const n = text.trim() === "" ? Number.NaN : Number(text);
  return Number.isFinite(n) ? n : null;
};

/** `texts` as the points of a chart whose categories were `old`: all numbers, or all text. */
export function categoryPoints(
  old: ChartPoints | undefined,
  texts: readonly string[],
  date1904: boolean,
): readonly number[] | readonly string[] {
  const held = (old?.points ?? []).filter((v): v is number => typeof v === "number");
  if (old?.kind !== "number" || held.length === 0) return texts;
  const drawn = drawnIn(old.formatCode, date1904);
  const own = heldBy(held, drawn);
  const dated = old.formatCode !== null && formatKind(old.formatCode) === "date";
  let near: ((text: string) => number | null) | null = null;
  const read = (text: string): number | null => {
    const n = own(text.trim());
    if (n !== null || !dated) return n ?? drawnFrom(text.trim(), drawn) ?? plain(text);
    near ??= daysNear(held, drawn);
    return near(text.trim());
  };
  const out = texts.map(read);
  return out.every((n) => n !== null) ? out : texts;
}
