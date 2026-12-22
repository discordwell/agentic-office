// Which of a chart's series each series line stands for: the one of its name, wherever the line stands, so a line
// deleted or moved leaves the others theirs. A name the chart does not have is a series renamed where its line stands
// between the same two series as one whose name is gone: the one of its values, else, of as many, the one at its place.
// Any other line is a new series, and a series no line stands for is taken out.
import type { ChartNode, SeriesNode } from "@agentic-office/service/ao/deck";

const valuesIn = (s: SeriesNode | undefined): string => s?.values.join("\u0000") ?? "";

/** For each of `now`'s series lines, in order, the base's series it stands for; undefined for a new one. */
export function seriesPairs(base: ChartNode, now: ChartNode): (SeriesNode | undefined)[] {
  const free = new Set(base.series.keys());
  const at = now.series.map((s): number | null => {
    const i = [...free].find((k) => base.series[k]?.name === s.name);
    if (i !== undefined) free.delete(i);
    return i ?? null;
  });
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
