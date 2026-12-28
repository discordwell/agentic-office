// The words that `theirs` changed in a printed line, stretch by stretch: those of them that may come over, and where they
// stand in a line that black has parted into several.
import { wordEdits, type Edit } from "@agentic-office/service/core/pdf/words";

const applied = (text: string, edits: readonly Edit[]): string => [...edits].sort((a, b) => b.from - a.from || b.to - a.to).reduce((t, e) => t.slice(0, e.from) + e.text + t.slice(e.to), text);

/** `now` as far as nothing in it is barred: with each stretch that was changed in `was` but for those that would bring something of it. */
export function harmless(was: string, now: string, barred: (text: string) => boolean): string {
  if (!barred(now)) return now;
  const taken: Edit[] = [];
  for (const e of wordEdits(was, now, false) ?? []) if (!barred(applied(was, [...taken, e]))) taken.push(e);
  return applied(was, taken);
}

/** The new text of each of several lines that are to say `text` together; what goes in where one ends and the next begins is the first one's. */
export function spread(lines: readonly string[], text: string): string[] {
  const edits = wordEdits(lines.join(" "), text, false) ?? [];
  let at = 0;
  const done = new Set<Edit>();
  return lines.map((line) => {
    const [from, to] = [at, at + line.length];
    at = to + 1;
    const own = edits.flatMap((e): Edit[] => {
      const holds = e.from === e.to ? !done.has(e) && e.from >= from && e.from <= to : e.from < to && e.to > from;
      if (!holds) return [];
      const first = !done.has(e);
      done.add(e);
      return [{ from: Math.max(e.from, from) - from, to: Math.min(e.to, to) - from, text: first ? e.text : "" }];
    });
    return applied(line, own).trim();
  });
}

/**
 * What `theirs` made of `was`, put onto what black left of it, `mine`: the black is no wording of somebody's that another
 * could clash with. `met`: they changed words that went black. Null where more than words out of it is different.
 */
export function besideBlack(was: string, theirs: string, mine: string): { readonly text: string; readonly met: boolean } | null {
  const [out, all] = [wordEdits(was, mine, false) ?? [], wordEdits(was, theirs, false) ?? []];
  if (out.some((e) => e.text !== "")) return null;
  const free = all.filter((e) => !out.some((o) => (e.from === e.to ? e.from > o.from && e.from < o.to : e.from < o.to && e.to > o.from)));
  return { text: applied(was, [...free, ...out]), met: free.length < all.length };
}
