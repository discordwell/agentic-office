// The items and numbered headings a save gave other numbers, as one that comes or goes before them does: read off the
// labels the two renderings show, since no operation of the save names them. Each run is what one sentence can say, the
// items that stand one after another in one list both before the save and after it. The numbers of captions are read
// the same way, those of one label a list.
import type { FolderBase, FolderNote, RenumberedItem } from "@agentic-office/contracts/folder";
import type { AnchorId } from "@agentic-office/types";
import { CAPTION_NUMBERS, CHAPTER_NUMBERS } from "@agentic-office/contracts/marks";
import { kindOfLabel } from "../docx/diff/index.ts";

interface Item {
  readonly anchor: AnchorId;
  readonly label: string;
  readonly list: number | string;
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

/** What stands before a caption's number, "Figure ", its chapter's with the sign behind it, "2-", and the number itself. */
const CAPTION = new RegExp(
  `(\\p{L}[\\p{L}\\p{M}.]*[ \\u00a0])(?:${CHAPTER_NUMBERS.source}([-–—.:]))?${CAPTION_NUMBERS.source}`,
  "u",
);

/** The blocks that hold a caption's number, by anchor, each with its label and number, "Figure 3". */
function captions(base: FolderBase): Map<AnchorId, Item> {
  const out = new Map<AnchorId, Item>();
  const count = new Map<string, number>();
  for (const [anchor, { block }] of base.blocks) {
    const [, label = "", , chapter = "", sign = "", , shown = ""] =
      ("text" in block ? CAPTION.exec(block.text) : null) ?? [];
    if (label === "") continue;
    const nth = count.get(label) ?? 0;
    count.set(label, nth + 1);
    out.set(anchor, { anchor, label: `${label}${chapter}${sign}${shown}`, list: label, nth });
  }
  return out;
}

export const numbersMoved = (before: FolderBase, after: FolderBase): FolderNote[] => [
  ...moved(numbered(before), numbered(after), after).map((n) => ({ ...n, note: "renumbered" as const })),
  ...moved(captions(before), captions(after), after).map((n) => ({ ...n, note: "renumbered" as const, captions: true as const })),
];

type Run = { readonly at: RenumberedItem["at"]; readonly items: readonly RenumberedItem[] };

function moved(had: ReadonlyMap<AnchorId, Item>, has: ReadonlyMap<AnchorId, Item>, after: FolderBase): Run[] {
  const runs: RenumberedItem[][] = [];
  let last: { readonly was: Item; readonly now: Item } | null = null;
  for (const now of has.values()) {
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
  return runs.flatMap((items) => (items[0] === undefined ? [] : [{ at: items[0].at, items }]));
}
