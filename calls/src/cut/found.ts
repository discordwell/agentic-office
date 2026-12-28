// The lines of a cut in a file that has moved on since it was made: each by Word's id of its paragraph, else by its words,
// the nearest to where it stood among those that read the same, else the most like it there.
import { alike } from "@agentic-office/service/core";
import { unitsOf, type Unit } from "../compare/units.ts";
import { within, type Laid, type Layout } from "../layout.ts";
import type { Place, Places } from "../types.ts";

/** What a block of the cut is in the file now, or none. */
export interface Found {
  readonly place: Place;
  /** The block's own line in the cut. */
  readonly line: Laid | undefined;
  readonly now: Laid | null;
}

/** So many lines to either side of its place a line that was changed is looked for, and so like it must it be. */
const NEAR = 40;
const LIKE = 0.5;

const wordsOf = (layout: Layout): ReadonlyMap<Laid, Unit> => new Map([...unitsOf(layout).values()].flat().map((u) => [u.line, u] as const));

export function found(small: Layout, places: Places, now: Layout): Found[] {
  const [cut, long] = [wordsOf(small), wordsOf(now)];
  const byPara = new Map(now.lines.flatMap((l) => (l.para === null ? [] : [[`${l.kind} ${l.para}`, l] as const])));
  const byWords = Map.groupBy(now.lines, (l) => `${l.part} ${l.kind} ${long.get(l)?.words ?? ""}`);
  const taken = new Set<Laid>();
  const out = places.blocks.map((place): { place: Place; line: Laid | undefined; now: Laid | null } => {
    const own = small.lines.filter((l) => l.partName === place.partName && l.at >= place.cutAt && l.at < place.cutAt + place.count);
    // A table is found by the first of its rows that is.
    return { place, line: own.find((l) => l.kind !== "table") ?? own[0], now: null };
  });
  /** How far lines stand now from where they stood, by the nearest one found before or after. */
  const shift = (place: Place): number => {
    const near = out.filter((x) => x.now !== null && x.place.partName === place.partName).sort((a, b) => Math.abs(a.place.at - place.at) - Math.abs(b.place.at - place.at))[0];
    return near?.now === undefined || near.now === null ? 0 : near.now.at - near.place.at;
  };
  const take = (x: (typeof out)[number], l: Laid | undefined): void => {
    if (l === undefined || taken.has(l)) return;
    taken.add(l);
    x.now = l;
  };
  for (const x of out) if (x.line?.para !== undefined && x.line.para !== null) take(x, byPara.get(`${x.line.kind} ${x.line.para}`));
  const nearest = (some: readonly Laid[], place: Place): Laid | undefined => {
    const at = place.at + shift(place);
    return some.filter((l) => !taken.has(l)).sort((a, b) => Math.abs(a.at - at) - Math.abs(b.at - at))[0];
  };
  for (const x of out) {
    if (x.now !== null || x.line === undefined) continue;
    const words = cut.get(x.line)?.words ?? "";
    // Blank lines are many, and one far from its place is another one.
    const some = (byWords.get(`${x.line.part} ${x.line.kind} ${words}`) ?? []).filter((l) => words.trim() !== "" || Math.abs(l.at - x.place.at - shift(x.place)) <= 1);
    take(x, nearest(some, x.place));
  }
  for (const x of out) {
    const { line, place } = x;
    if (x.now !== null || line === undefined) continue;
    const words = cut.get(line)?.words ?? "";
    const at = place.at + shift(place);
    const near = now.lines.filter((l) => l.part === line.part && l.kind === line.kind && !taken.has(l) && Math.abs(l.at - at) <= NEAR);
    const [best] = near.map((l) => ({ l, like: alike(words, long.get(l)?.words ?? "") })).sort((a, b) => b.like - a.like || Math.abs(a.l.at - at) - Math.abs(b.l.at - at));
    if (best !== undefined && best.like >= LIKE) take(x, best.l);
  }
  return out.map((x) => {
    const table = small.lines.find((l) => l.partName === x.place.partName && l.at === x.place.cutAt && l.kind === "table");
    const whole = table !== undefined && x.line !== undefined && within(x.line, table) && small.lines.filter((l) => within(l, table)).every((l) => l.at < x.place.cutAt + x.place.count);
    return whole && x.now !== null && x.place.count > rowsIn(small, x.line) ? { ...x, now: now.lines.findLast((l) => l.kind === "table" && within(x.now as Laid, l)) ?? x.now } : x;
  });
}

/** How many paragraphs a row has: up to the next line that stands beside it. */
function rowsIn({ lines }: Layout, row: Laid | undefined): number {
  const next = row === undefined ? undefined : lines.find((l) => l.partName === row.partName && l.at > row.at && l.path.length === row.path.length);
  return row === undefined || next === undefined ? Number.POSITIVE_INFINITY : next.at - row.at;
}
