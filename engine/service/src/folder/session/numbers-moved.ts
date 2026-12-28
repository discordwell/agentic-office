// The items and numbered headings a save gave other numbers, as one that comes or goes before them does: read off the
// labels the two renderings show, since no operation of the save names them. Each run is what one sentence can say, the
// items that stand one after another in one list both before the save and after it. The numbers of captions are read
// the same way, those of one label a list.
import type { ProjectedBlock } from "@agentic-office/contracts";
import type { FolderBase, FolderNote, RenumberedItem } from "@agentic-office/contracts/folder";
import type { AnchorId } from "@agentic-office/types";
import { captionLead } from "@agentic-office/contracts/marks";
import { keptWith, partsOf } from "../../core/kept.ts";
import { kindOfLabel } from "../docx/diff/index.ts";

interface Item {
  readonly anchor: AnchorId;
  readonly label: string;
  readonly list: number | string;
  /** Its place among the rendering's numbered blocks. */
  readonly nth: number;
}

/** What numbers a block: its label, and the list it counts in. */
type Numbered = Omit<Item, "nth">;
type Part = FolderBase["blocks"];
interface InPart {
  readonly items: readonly Numbered[];
  /** How many of each list there are. */
  readonly counts: ReadonlyMap<number | string, number>;
}
type Read = (block: ProjectedBlock) => Omit<Numbered, "anchor"> | null;

/** The blocks a rendering numbers, a bullet aside. */
const itemOf: Read = (block) => {
  const list = "text" in block ? block.list : null;
  return list === null || list.label === null || kindOfLabel(list.label) !== "number" ? null : { label: list.label, list: list.listId };
};
/** The blocks that start with a caption's number, each with its label and number, "Figure 3". */
const captionOf: Read = (block) => {
  const lead = "text" in block ? captionLead(block.text) : null;
  return lead === null ? null : { label: lead.shown, list: lead.label };
};

function readPart(part: Part, read: Read): InPart {
  const items = [...part].flatMap(([anchor, { block }]) => {
    const own = read(block);
    return own === null ? [] : [{ anchor, ...own }];
  });
  return { items, counts: new Map([...Map.groupBy(items, (x) => x.list)].map(([list, all]) => [list, all.length])) };
}
const itemsBy = keptWith<InPart>();
const captionsBy = keptWith<InPart>();

/**
 * The numbered blocks by anchor, but those of the parts `shared`, which another rendering has too: their numbers are the
 * same there. `whole`: the blocks of every list count as one, and not each list's for itself.
 */
function numbered(base: FolderBase, shared: ReadonlySet<Part>, by: typeof itemsBy, read: Read, whole: boolean): Map<AnchorId, Item> {
  const out = new Map<AnchorId, Item>();
  const count = new Map<number | string, number>();
  const list = (x: number | string): number | string => (whole ? "" : x);
  for (const part of partsOf(base.blocks)) {
    const { items, counts } = by(part, [], () => readPart(part, read));
    if (shared.has(part)) for (const [l, n] of counts) count.set(list(l), (count.get(list(l)) ?? 0) + n);
    else
      for (const x of items) {
        const nth = count.get(list(x.list)) ?? 0;
        count.set(list(x.list), nth + 1);
        out.set(x.anchor, { ...x, nth });
      }
  }
  return out;
}

export function numbersMoved(before: FolderBase, after: FolderBase): FolderNote[] {
  const had = new Set<Part>(partsOf(before.blocks));
  const shared = new Set(partsOf(after.blocks).filter((p) => had.has(p)));
  const runs = (by: typeof itemsBy, read: Read, whole: boolean): Run[] =>
    moved(numbered(before, shared, by, read, whole), numbered(after, shared, by, read, whole), after);
  return [
    ...runs(itemsBy, itemOf, true).map((n) => ({ ...n, note: "renumbered" as const })),
    ...runs(captionsBy, captionOf, false).map((n) => ({ ...n, note: "renumbered" as const, captions: true as const })),
  ];
}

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
