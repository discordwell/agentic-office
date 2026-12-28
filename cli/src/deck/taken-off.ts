// What a save took off with the slides and pieces it deleted, of what stands elsewhere: a link that led to a deleted
// slide, its words left as they were, a slide's entry in a custom show, an animation of a piece that stays. A slide's
// place in its section goes with the slide, and an animation with its piece, so neither is named.
import type { DeckApplied } from "@agentic-office/contracts";
import type { Layout } from "@agentic-office/deck/folder";

const IN_SECTION = /^slide \d+'s place in section /u;

export function takenOff(applied: readonly DeckApplied[], layout: Layout): string[] {
  const text = [...layout.files.values()].map((f) => f.text).join("\n");
  const stands = (r: string): boolean => [...r.matchAll(/\{[a-z0-9]+\}/gu)].every(([a]) => text.includes(a));
  const times = new Map<string, number>();
  for (const r of applied.flatMap((a) => a.removedWith)) if (!IN_SECTION.test(r) && stands(r)) times.set(r, (times.get(r) ?? 0) + 1);
  return [...times].map(([r, n]) => `- ${r}${n === 1 ? "" : `, in ${n} places`}`);
}
