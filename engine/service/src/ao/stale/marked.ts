// Lines that each end in a number of one thing, "(5 marks)", "[10 min]", as a test's questions and a meeting's points do,
// and what the text says of them all: "There are 20 marks in all", "Answer all five questions". Certain where they made
// that number before a save and make another since.
import type { Unsaid } from "./own-words.ts";
import type { Place } from "./places.ts";
import { numberOf } from "./said-twice.ts";

const PART = /[([](?<n>\d+(?:\.\d+)?)[ \u00a0]?(?<unit>\p{L}+)[)\]]\s*\.?\s*$/u;
/** Lines from which on they are parts of one whole. */
const FEW = 3;
const unitOf = (word: string): string => word.toLowerCase().replace(/(?<=\p{L}{2})(?:utes?|s)$/u, "");
/** What such lines are called where a text counts them. */
const LINES = "questions?|parts?|items?|points?|tasks?|topics?|exercises?|sections?";
const NUMBER = String.raw`\d+(?:\.\d+)?|\p{L}+(?:-\p{L}+)?`;

interface Part {
  readonly place: Place;
  readonly n: number;
}
/** The lines by what they count. */
function partsIn(places: readonly Place[]): Map<string, Part[]> {
  const all = places.flatMap((place) => {
    if (place.cells !== undefined || place.kind === "running" || place.kind === "unseen" || place.kind === "aside") return [];
    const g = PART.exec(place.text)?.groups;
    return g === undefined ? [] : [{ place, n: Number(g["n"]), unit: unitOf(g["unit"] ?? "") }];
  });
  return Map.groupBy(all, (p) => p.unit);
}

/** What a text says of the lines: their sum, or how many they are. */
interface Said {
  readonly place: Place;
  readonly at: number;
  readonly text: string;
  readonly n: number;
  readonly of: "sum" | "count";
}
function saidIn(places: readonly Place[], unit: string, parts: ReadonlySet<string>): Said[] {
  const [sums, counts] = [new RegExp(`(?<![\\p{L}\\p{N}.,/-])(?<n>${NUMBER})[ \\u00a0-](?<unit>${unit}\\p{L}*)`, "giu"), new RegExp(`(?<![\\p{L}\\p{N}.,/-])(?<n>${NUMBER})[ \\u00a0](?:${LINES})(?!\\p{L})`, "giu")];
  const read = (w: string): number => (/^\d/u.test(w) ? Number(w) : (numberOf(w) ?? 0));
  return places.flatMap((place): Said[] => {
    if (parts.has(place.id) || place.kind === "unseen") return [];
    return [
      ...[...place.text.matchAll(sums)].filter((m) => unitOf(m.groups?.["unit"] ?? "") === unit).map((m) => ({ place, at: m.index, text: m[0], n: read(m.groups?.["n"] ?? ""), of: "sum" as const })),
      ...[...place.text.matchAll(counts)].map((m) => ({ place, at: m.index, text: m[0], n: read(m.groups?.["n"] ?? ""), of: "count" as const })),
    ];
  });
}

/** The lines that a statement can speak of: all of them, or those of the part it stands at the head of. */
function runsFor(said: Place, places: readonly Place[], all: readonly Part[]): Part[][] {
  const order = new Map(places.map((p, k) => [p.id, k]));
  const at = order.get(said.id) ?? -1;
  const end = places.findIndex((p, k) => k > at && p.kind === "head" && (said.kind !== "head" || (p.level ?? 0) <= (said.level ?? 0)));
  const own = all.filter((p) => { const k = order.get(p.place.id) ?? -1; return k > at && (end < 0 || k < end); });
  return own.length === all.length || own.length < FEW ? [[...all]] : [own, [...all]];
}
const made = (run: readonly Part[], of: Said["of"]): number => (of === "count" ? run.length : Math.round(run.reduce((n, p) => n + p.n, 0) * 100) / 100);

export function unmarkedIn(before: readonly Place[], after: readonly Place[]): Unsaid[] {
  const [olds, news] = [partsIn(before), partsIn(after)];
  return [...olds].flatMap(([unit, was]): Unsaid[] => {
    const now = news.get(unit) ?? [];
    if (was.length < FEW || now.length < 2) return [];
    const [had, has] = [new Set(was.map((p) => p.place.id)), new Set(now.map((p) => p.place.id))];
    const saidNow = saidIn(after, unit, has);
    return saidIn(before, unit, had).flatMap((s): Unsaid[] => {
      const runs = runsFor(s.place, before, was);
      const k = runs.findIndex((run) => made(run, s.of) === s.n);
      const is = saidNow.filter((x) => x.place.id === s.place.id && x.of === s.of);
      const [own] = is;
      if (k < 0 || own === undefined || is.length > 1) return [];
      const nowRuns = runsFor(own.place, after, now);
      const run = nowRuns[runs.length === nowRuns.length ? k : 0] ?? [];
      const makes = made(run, s.of);
      if (makes === own.n || nowRuns.some((r) => made(r, s.of) === own.n)) return [];
      const like = run[0]?.place.text ?? "";
      const words = PART.exec(like)?.groups?.["unit"] ?? unit;
      const told = s.of === "count" ? { was: `the number of the lines with ${words} in brackets`, now: `there are ${makes} now` } : { was: `the sum of the ${words} in brackets`, now: `they make ${makes} now` };
      return [{ place: own.place, at: own.at, shows: own.text, ...told, figures: [own.text] }];
    });
  });
}
