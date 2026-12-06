// A delete that doc.revert took back: the revert's insert names the delete in `restores`. A walk through the history
// that crosses both sees lines that never left, so a cell, a range or a formula on them maps to where the revert put
// them back, not to a line the revert made. Each shift between the two is placed as if the lines had stayed. A
// history this cannot place (lines held at one place, a delete across held lines) is walked as it is.
import type { DraftCoordinates, LineShift } from "@agentic-office/contracts";
import type { DraftRev, SheetKey } from "@agentic-office/types";

/** Lines a delete took that a later shift of the walk puts back, and the line they sit before now. */
interface Held {
  readonly key: string;
  readonly sheet: SheetKey;
  readonly axis: "row" | "col";
  at: number;
  readonly count: number;
}

const keyOf = (draft: number, index: number): string => `${draft}:${index}`;
const restoring = (s: LineShift): string | null =>
  s.restores === undefined ? null : keyOf(s.restores.draft, s.restores.index);

/** Each held group moved by an ordinary shift; false when a delete takes the line a group sits before and others. */
function moveHeld(here: readonly Held[], s: LineShift): boolean {
  const end = s.at - s.delta;
  if (s.delta < 0 && here.some((h) => h.at > s.at && h.at < end)) return false;
  for (const h of here) if (s.delta > 0 ? h.at >= s.at : h.at >= end) h.at += s.delta;
  return true;
}

const clash = (held: readonly Held[]): boolean =>
  held.some((h, i) =>
    held.some((x, j) => j > i && x.sheet === h.sheet && x.axis === h.axis && x.at === h.at),
  );

/**
 * The drafts with each delete in `back` held, not applied, and the shift that puts it back dropped; every other shift
 * placed as the held lines leave it. Null when the walk cannot be placed.
 */
function placed(
  drafts: readonly DraftCoordinates[],
  back: ReadonlySet<string>,
): { drafts: DraftCoordinates[]; held: Held[] } | null {
  const held: Held[] = [];
  const out: DraftCoordinates[] = [];
  for (const d of drafts) {
    const shifts: LineShift[] = [];
    for (const [i, s] of d.shifts.entries()) {
      const here = held.filter((h) => h.sheet === s.sheet && h.axis === s.axis);
      const puts = restoring(s);
      const group = puts === null ? undefined : here.find((h) => h.key === puts);
      if (group !== undefined) {
        if (group.at !== s.at) return null;
        held.splice(held.indexOf(group), 1);
        for (const h of here) if (h !== group && h.at > s.at) h.at += s.delta;
        continue;
      }
      const before = here
        .filter((h) => (s.delta > 0 ? h.at < s.at : h.at <= s.at))
        .reduce((n, h) => n + h.count, 0);
      if (!moveHeld(here, s)) return null;
      if (s.delta < 0 && back.has(keyOf(d.draft, i)))
        held.push({
          key: keyOf(d.draft, i),
          sheet: s.sheet,
          axis: s.axis,
          at: s.at,
          count: -s.delta,
        });
      else shifts.push({ ...s, at: s.at + before });
      if (clash(held)) return null;
    }
    out.push({ ...d, shifts });
  }
  return { drafts: out, held };
}

/** The drafts as a walk through them sees them: each delete that a later draft of the walk puts back never happened. */
export function uncrossed(drafts: readonly DraftCoordinates[]): readonly DraftCoordinates[] {
  const inWalk = new Set(drafts.map((d) => d.draft));
  const back = new Set<string>();
  for (const d of drafts)
    for (const s of d.shifts)
      if (s.restores !== undefined && inWalk.has(s.restores.draft))
        back.add(keyOf(s.restores.draft, s.restores.index));
  if (back.size === 0) return drafts;
  const p = placed(drafts, back);
  return p === null || p.held.length > 0 ? drafts : p.drafts;
}

/**
 * The line before which the lines delete `taken` took would be put back after the last of `drafts`, the first of
 * which is the delete's own draft; null when the walk cannot be placed.
 */
export function heldAt(
  drafts: readonly DraftCoordinates[],
  taken: { readonly draft: DraftRev; readonly index: number },
): number | null {
  const back = new Set([keyOf(taken.draft, taken.index)]);
  for (const d of drafts)
    for (const s of d.shifts)
      if (s.restores !== undefined) back.add(keyOf(s.restores.draft, s.restores.index));
  return (
    placed(drafts, back)?.held.find((h) => h.key === keyOf(taken.draft, taken.index))?.at ?? null
  );
}
