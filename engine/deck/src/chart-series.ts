// Which of a chart's series each series line stands for: the one of its name, wherever the line stands, so a line
// deleted or moved leaves the others theirs. A name the chart does not have is a series renamed where its line stands
// between the same two series as one whose name is gone: the one of its values, else, of as many, the one at its place.
// Any other line is a new series, and a series no line stands for is taken out. Of two of one name, the line with a
// series' values stands for it. Lines whose names all move on, as a
// chart led on by a month has them, are new data in the same places: each stands for the series at its place.
import { oneLine, type ChartNode, type SeriesNode } from "@agentic-office/service/ao/deck";
import { looksMoved, newInPlace } from "@agentic-office/service/core/charts";
import { LOOKS_SAID } from "@agentic-office/service/ao";

const valuesIn = (s: SeriesNode | undefined): string => s?.values.join("\u0000") ?? "";

/** For each of `now`'s series lines, in order, the base's series of its name, each taken once; null for none. */
function named(base: ChartNode, now: ChartNode): (number | null)[] {
  const free = new Set(base.series.keys());
  const take = (s: SeriesNode, like: (b: SeriesNode | undefined) => boolean): number | null => {
    const i = [...free].find((k) => base.series[k]?.name === s.name && like(base.series[k]));
    if (i !== undefined) free.delete(i);
    return i ?? null;
  };
  const same = now.series.map((s) => take(s, (b) => valuesIn(b) === valuesIn(s)));
  return now.series.map((s, i) => same[i] ?? take(s, () => true));
}

/** Whether names do not tell the chart's series apart: two are of one name, or one of its own has none. */
export const namesAlike = (base: ChartNode, now: ChartNode): boolean =>
  base.series.some((s) => s.name === "") || [base, now].some((c) => new Set(c.series.map((s) => s.name)).size < c.series.length);

/** The place an op names a series line by beside its name, where names do not tell the series apart. */
export const atPlace = (base: ChartNode, now: ChartNode, s: SeriesNode): { readonly at?: number } =>
  namesAlike(base, now) ? { at: now.series.indexOf(s) } : {};

/** Whether the series lines are new data in the same places (newInPlace), every value of theirs on its line. */
export const ledOn = (base: ChartNode, now: ChartNode): boolean =>
  !now.series.some((s) => s.cut) && newInPlace(named(base, now), base.series.length);

/** For each of `now`'s series lines, in order, the base's series it stands for; undefined for a new one. */
export function seriesPairs(base: ChartNode, now: ChartNode): (SeriesNode | undefined)[] {
  if (ledOn(base, now)) return [...base.series];
  const at = named(base, now);
  const free = new Set([...base.series.keys()].filter((i) => !at.includes(i)));
  const pair = (j: number, i: number): void => {
    at[j] = i;
    free.delete(i);
  };
  for (let j = 0; j < at.length; j++) {
    if (at[j] !== null) continue;
    let end = j;
    while (end < at.length && at[end] === null) end++;
    const [a, b] = [j === 0 ? -1 : (at[j - 1] ?? -1), at[end] ?? base.series.length];
    const between = (): number[] => [...free].filter((i) => i > Math.min(a, b) && i < Math.max(a, b));
    const lines = [...Array(end - j).keys()].map((k) => k + j);
    for (const k of lines) {
      const same = between().filter((i) => valuesIn(base.series[i]) === valuesIn(now.series[k]));
      if (same.length === 1 && same[0] !== undefined) pair(k, same[0]);
    }
    const left = lines.filter((k) => at[k] === null);
    const gone = between();
    if (left.length === gone.length) left.forEach((k, n) => pair(k, gone[n] ?? 0));
    j = end;
  }
  return at.map((i) => (i === null ? undefined : base.series[i]));
}

/** Whether the lines stand in another order than the chart's own series and then the new ones. */
export function seriesMoved(base: ChartNode, pairs: readonly (SeriesNode | undefined)[]): boolean {
  const at = pairs.map((b) => (b === undefined ? base.series.length : base.series.indexOf(b)));
  return at.some((k, i) => k < (at[i - 1] ?? -1));
}

/** A series' colour that came along with its line where the lines are led on, and the one its place draws in. */
interface ColourLeft {
  readonly line: number;
  readonly name: string;
  readonly came: string;
  readonly drawn: string | null;
}

/**
 * The colours of lines moved up or down whole where a new line names none: each is the look of the series that stood
 * there, and written it would be the new one's too. A new line with a colour of its own makes every colour typed.
 */
export function coloursLeft(base: ChartNode, now: ChartNode): ColourLeft[] {
  if (!ledOn(base, now)) return [];
  const at = named(base, now);
  const own = (i: number): string | null | undefined => base.series[at[i] ?? -1]?.colour;
  const whole = now.series.every((s, i) => s.colour === null || s.colour === own(i));
  const bare = now.series.some((s, i) => at[i] === null && s.colour === null);
  if (!whole || !bare) return [];
  return now.series.flatMap((s, i) => {
    const drawn = base.series[i]?.colour ?? null;
    return s.colour === null || s.colour === drawn ? [] : [{ line: s.line, name: s.name, came: s.colour, drawn }];
  });
}

/** What the series' looks went by, for the receipt, where the lines give one that stays another place. */
export function looksSaid(base: ChartNode, now: ChartNode): string[] {
  if (!looksMoved(named(base, now))) return [];
  if (!ledOn(base, now)) return [LOOKS_SAID.name];
  const left = coloursLeft(base, now).map(
    (x) =>
      `"${oneLine(x.name)}" is drawn in ${x.drawn === null ? "" : `${x.drawn}, `}its place's colour${x.drawn === null ? "" : ","} and not in the ${x.came} that came with its line`,
  );
  return [LOOKS_SAID.place, ...left];
}
