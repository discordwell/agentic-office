// "1. text", the folder's way to write a numbered item, typed in a list whose own numbers have another form: A. B. C.,
// (a) (b), or 1 2 3 with no full stop. The document numbers the line, so it is an item of that list.
import type { AnchorId } from "@agentic-office/types";
import { beside, blockOf, isItemLine, levelOf } from "./item-lines.ts";
import { followsOn, kindOfLabel } from "./lists.ts";
import type { Entry } from "./seq.ts";

/** A number alone, as digits, 2 or 2.1, letters or roman numerals, with no more than a sign or brackets around it. */
const PLAIN = /^\(?(?:\d+(?:\.\d+)*|([A-Za-z])\1*|[ivxlcdm]+)[.)]?$/iu;

interface Item {
  readonly anchor: AnchorId;
  /** The document has it at the level its line shows; the save sets any other to that level. */
  readonly stays: boolean;
  readonly list: number | null;
  readonly label: string;
}

/**
 * The nearest item of the document at `level` from `index` on one side, in the line's run of item lines, deeper items
 * and new ones passed over; null where it is not numbered, or leaves its list in this save.
 */
function itemBeside(
  seq: readonly Entry[],
  index: number,
  step: 1 | -1,
  level: number,
  moved: boolean,
): Item | null {
  const inRun = (k: number): boolean => isItemLine(seq[k]) && levelOf(seq[k]) >= level;
  for (let k = beside(seq, index, step); inRun(k); k = beside(seq, k, step)) {
    const b = levelOf(seq[k]) === level ? blockOf(seq[k], moved) : undefined;
    if (b === undefined) continue;
    if (b.kind !== "list_item" || b.inCell !== null || seq[k]?.reform === true) return null;
    const label = b.list?.label ?? "";
    return kindOfLabel(label) === "number"
      ? {
          anchor: b.anchor,
          stays: (b.list?.level ?? 0) === level - 1,
          list: b.list?.listId ?? null,
          label,
        }
      : null;
  }
  return null;
}

/** Whether the line typed after `index` at its level goes on from "1.": the two number a list of their own. */
function goesOn(seq: readonly Entry[], index: number, level: number): boolean {
  let k = index + 1;
  while (levelOf(seq[k]) > level) k++;
  const next = levelOf(seq[k]) === level ? seq[k]?.typed : undefined;
  return next !== undefined && followsOn("1.", next);
}

/**
 * The item whose list a new line typed "1. " joins though that list numbers in another form: between two items of one
 * list, that list's; at its end or its start, one numbered plainly (PLAIN), unless the lines typed after it count on
 * from it, "1." and "2.", which are a list of their own there. It copies that item, or takes its list at the line's
 * level where the save sets the item's (`join`). Null for none.
 */
export function bareNumberLike(
  seq: readonly Entry[],
  index: number,
  level: number,
  moved: boolean,
): { readonly like: AnchorId } | { readonly join: AnchorId } | null {
  const e = seq[index];
  if (e?.kind !== "number" || e.typed !== "1." || e.numbers !== undefined) return null;
  const above = itemBeside(seq, index, -1, level, moved);
  const below = itemBeside(seq, index, 1, level, moved);
  const near = above ?? below;
  if (near === null) return null;
  const between = above !== null && above.list !== null && above.list === below?.list;
  if (!between && (!PLAIN.test(near.label) || goesOn(seq, index, level))) return null;
  return near.stays ? { like: near.anchor } : { join: near.anchor };
}
