// A run under a pending format change split into several: each piece keeps the change, as its writer copies the run's
// properties, and so does what is typed among them (paragraph.ts newRuns), but no two revision elements may share a w:id
// (ECMA-376 Part 1 17.13.5). The first piece that stays keeps the change's own and the others get new ones; of one
// author and date, they are pieces of the one change (registry/split-formats.ts).

const ATTRIBUTES = String.raw`(?:\s+[\w:.-]+\s*=\s*(?:"[^"]*"|'[^']*'))*`;
const RUN_CHANGE = new RegExp(String.raw`<(?:[\w.-]+:)?rPrChange${ATTRIBUTES}\s*/?>`, "gu");
const ID = /(\s(?:[\w.-]+:)?id\s*=\s*)(?:"([^"]*)"|'([^']*)')/u;

const idOf = (tag: string): string => {
  const m = ID.exec(tag);
  return (m?.[2] ?? m?.[3] ?? "").trim();
};

const renumbered = (tag: string, next: () => number): string =>
  tag.replace(ID, (_, name: string) => `${name}"${next()}"`);

/**
 * A run's properties for a piece that is not to have the change's own id: one an edit deletes while others stay, and
 * words of a pending insertion, which can go again.
 */
export const pieceProps = (rPr: string, next: () => number): string =>
  rPr.replace(RUN_CHANGE, (tag) => renumbered(tag, next));

/** Whether new markup holds the format change that the run properties `rPr` hold, under its own id. */
export const holdsChange = (rPr: string, xml: string): boolean =>
  [...rPr.matchAll(RUN_CHANGE)].some(([tag]) => xml.includes(tag));

/** A part's text `now`, written from `was`, with an id from `next` on each run format change that `now` repeats. */
export function splitFormatsNumbered(was: string, now: string, next: () => number): string {
  if (!now.includes("rPrChange")) return now;
  const left = new Map<string, number>();
  for (const [tag] of was.matchAll(RUN_CHANGE)) left.set(idOf(tag), (left.get(idOf(tag)) ?? 0) + 1);
  return now.replace(RUN_CHANGE, (tag) => {
    const id = idOf(tag);
    const held = left.get(id);
    // Not in the part before: a change this write makes, under an id of its own.
    if (held === undefined) return tag;
    left.set(id, held - 1);
    return held > 0 ? tag : renumbered(tag, next);
  });
}
