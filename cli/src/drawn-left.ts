// What Word will draw wrong in a file that saves of the work made so (core/drawn, the turn card's `drawn`), as faults
// of the file: words a fixed height cuts off, a heading alone at a page's foot. Each stands while the card of a later
// save still has a fault at its place, in the words that save finds there. What the file came with is not the work's,
// and words that fit by a hair are said by the save that made them so.
import type { ChangeCard } from "@agentic-office/contracts";
import type { LineAt } from "@agentic-office/contracts/folder";
import type { StillFault } from "@agentic-office/service/ao/found";

/** What is seen and what puts it right, which a fault's text holds one after the other. */
function halves(text: string): { readonly seen: string; readonly fix: string } {
  const apart = [text.lastIndexOf("; "), text.lastIndexOf(": ")].find((at) => at >= 0) ?? text.length;
  const fix = text.slice(apart + 2);
  return { seen: text.slice(0, apart), fix: `${fix.slice(0, 1).toUpperCase()}${fix.slice(1)}` };
}

/** The faults of the save's `card` that the work made: this save, or one before that `stood` lists. */
export function drawnLeft(
  card: Pick<ChangeCard, "drawn" | "drawnNow"> | undefined,
  stood: readonly StillFault[],
  lineOf: (anchor: string) => LineAt | null,
): StillFault[] {
  const had = new Set(stood.map((f) => f.key));
  const fresh = (card?.drawn ?? []).filter((d) => d.before !== true && d.hair !== true);
  return (card?.drawnNow ?? []).flatMap((d): StillFault[] => {
    const key = `drawn ${d.anchor} ${d.place}`;
    if (!had.has(key) && !fresh.some((x) => x.anchor === d.anchor && x.text === d.text)) return [];
    const at = lineOf(d.anchor);
    return [
      {
        key,
        at: at === null ? `{${d.anchor}}` : `${at.file} line ${at.line}`,
        ...halves(d.text),
        rank: 1,
        named: true,
        line: `: ${d.text}.`,
      },
    ];
  });
}
