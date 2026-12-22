// The heading of the document a new heading copies, and with it the list its number comes from.
import type { AnchorId } from "@agentic-office/types";
import { sameNumberForm } from "./number-form.ts";
import type { Entry } from "./seq.ts";

/**
 * The nearest heading of the line's level, of those whose number has the form of the one typed on the line where any
 * has (`label`), so "# Appendix B" beside the last section still copies ⟨Appendix A⟩. With no number typed, one that
 * a list numbers above it comes before one of another list below it: a section put in last is no appendix.
 */
export function headingLike(
  seq: readonly Entry[],
  index: number,
  level: number,
  label: string | null,
): AnchorId | null {
  const all = seq.flatMap((e, k) => {
    const b = e.base?.block;
    if (k === index || b?.kind !== "heading" || b.headingLevel !== level) return [];
    return [{ b, d: Math.abs(k - index) + (k > index ? 0.5 : 0), above: k < index }];
  });
  const near = [...all].sort((x, y) => x.d - y.d);
  const formed =
    label === null ? undefined : near.find((x) => sameNumberForm(x.b.list?.label ?? "", label));
  const first = formed ?? near[0];
  const above = near.find((x) => x.above);
  const lists = [first?.b.list?.listId, above?.b.list?.listId];
  const other = lists.every((id) => id !== undefined) && lists[0] !== lists[1];
  return ((formed === undefined && other ? above : first)?.b.anchor) ?? null;
}
