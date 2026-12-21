// The items and numbered headings a save gave other numbers, as one that comes or goes before them does: read off the
// labels the two renderings show, since no operation of the save names them. Each run is what one sentence can say, the
// items that stand one after another in one list both before the save and after it.
import type { FolderBase, FolderNote, RenumberedItem } from "@agentic-office/contracts/folder";
import type { AnchorId } from "@agentic-office/types";
import { kindOfLabel } from "../docx/diff/index.ts";

interface Item {
  readonly anchor: AnchorId;
  readonly label: string;
  readonly list: number;
  /** Its place among the rendering's numbered blocks. */
  readonly nth: number;
}

/** The blocks a rendering numbers, by anchor, a bullet aside. */
function numbered(base: FolderBase): Map<AnchorId, Item> {
  const out = new Map<AnchorId, Item>();
  for (const [anchor, { block }] of base.blocks) {
    const list = "text" in block ? block.list : null;
    if (list === null || list.label === null || kindOfLabel(list.label) !== "number") continue;
    out.set(anchor, { anchor, label: list.label, list: list.listId, nth: out.size });
  }
  return out;
}

export function numbersMoved(before: FolderBase, after: FolderBase): FolderNote[] {
  const had = numbered(before);
  const runs: RenumberedItem[][] = [];
  let last: { readonly was: Item; readonly now: Item } | null = null;
  for (const now of numbered(after).values()) {
    const was = had.get(now.anchor);
    const at = after.blocks.get(now.anchor)?.at;
    if (was === undefined || at === undefined || was.label === now.label) continue;
    const goesOn =
      last !== null &&
      was.nth === last.was.nth + 1 &&
      now.nth === last.now.nth + 1 &&
      now.list === last.now.list;
    const item = { anchor: now.anchor, at, was: was.label, now: now.label };
    if (goesOn) runs.at(-1)?.push(item);
    else runs.push([item]);
    last = { was, now };
  }
  return runs.flatMap((items) =>
    items[0] === undefined ? [] : [{ note: "renumbered" as const, at: items[0].at, items }],
  );
}
