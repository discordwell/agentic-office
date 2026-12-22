// A line under a piece that sets one thing of it, a chart's `series "Name"`, `legend` or stacking, an `alt:`, put back
// into the new layout when a save did not write it: in place of the fresh line that sets that thing, or, where the
// agent's file has it on more lines than the fresh one (a series line copied), beside the fresh lines, all of which stay.

/** A line that sets one thing of the piece above it, which the piece's block holds once, unanchored. */
const KEYED =
  /^\s+(series "[^"]*"|label "[^"]*" \d+|title|categories|legend|text size|text colou?r|number format|value axis|second value axis|gridlines|data labels|first at|axes|labels|alt|alt title|(?:category|value|second value|date|series) axis title|stacked|100% stacked)(?=:|$| )/u;

/** What a line under a piece sets: a chart's `series "Name"`, `legend` or stacking, an `alt:`; null for words. */
export function keyOf(l: string): string | null {
  const m = KEYED.exec(l)?.[1];
  return m === undefined ? null : m.endsWith("stacked") ? "stacked" : m;
}

/** The agent's lines above line n in its block, nearest first: up to the line at the left edge that heads it. */
function aboveIn(agent: readonly string[], n: number): string[] {
  const out: string[] = [];
  for (let k = n - 2; k >= 0; k--) {
    const l = agent[k] ?? "";
    if (l.trim() !== "" && !/^\s/u.test(l)) break;
    out.push(l);
  }
  return out;
}

/** Those below line n in its block, down to the next line at the left edge. */
function belowIn(agent: readonly string[], n: number): string[] {
  const next = agent.findIndex((l, i) => i >= n && l.trim() !== "" && !/^\s/u.test(l));
  return agent.slice(n, next < 0 ? undefined : next);
}

/** Whether the agent's line n stands under a new piece's line, which has no anchor: it sets nothing of the piece above that. */
function underNew(agent: readonly string[], n: number): boolean {
  const head = agent.slice(0, n - 1).findLast((l) => l.trim() !== "" && !/^\s/u.test(l));
  return head !== undefined && !/^(?:notes )?\{/u.test(head);
}

/** The block a line at `depth` stands in under line `k`: its head, `k` or the nearest line above further out, and its end. */
export function blockAt(out: readonly string[], k: number, depth: number): readonly [number, number] {
  const of = (i: number): number => (out[i] ?? "").search(/\S|$/u);
  let head = k;
  while (head > 0 && of(head) >= depth) head--;
  let end = head + 1;
  while (end < out.length && of(end) > of(head)) end++;
  return [head, end];
}

/**
 * A series line `l` of a name no fresh line has, put back in place of the first fresh series line whose name none of the
 * agent's lines of the chart, `typed`, has, as a series named anew: where it went, or null.
 */
function renamedBack(out: string[], [k, end]: readonly [number, number], typed: readonly string[], l: string): number | null {
  const names = new Set(typed.map(keyOf));
  const isSeries = (x: string): boolean => keyOf(x)?.startsWith("series ") === true;
  const at = isSeries(l) ? out.findIndex((x, i) => i > k && i < end && isSeries(x) && !names.has(keyOf(x))) : -1;
  if (at < 0) return null;
  out[at] = l;
  return at;
}

/**
 * Agent's line n, `l`, put back among the lines of its piece, out's from `k` up to `end`: where it went; null for a
 * line that sets nothing, one of a new piece, or a thing no fresh line of the piece sets.
 */
export function keyedBack(
  out: string[],
  [k, end]: readonly [number, number],
  agent: readonly string[],
  n: number,
  l: string,
): number | null {
  const key = keyOf(l);
  if (key === null || underNew(agent, n)) return null;
  const fresh = out.flatMap((x, i) => (i > k && i < end && keyOf(x) === key ? [i] : []));
  const above = aboveIn(agent, n);
  if (fresh.length === 0) return renamedBack(out, [k, end], [...above, l, ...belowIn(agent, n)], l);
  const same = fresh[above.filter((x) => keyOf(x) === key).length];
  if (same !== undefined) {
    out[same] = l;
    return same;
  }
  const prev = out.findIndex((x, i) => i > k && i < end && x === above[0]);
  const at = (prev < 0 ? (fresh.at(-1) ?? k) : prev) + 1;
  out.splice(at, 0, l);
  return at;
}
