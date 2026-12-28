// The list and the style a new item line takes. It copies an item of the list it joins (list-plan.ts), one this
// save takes out too, so a list whose last item is written anew keeps its look; its [tag] names its style, and a
// List Bullet or List Number its list's kind; a clause typed with its number looks as the document's clauses do
// (clause-like.ts); with no item to copy it starts a list, in the look the core gives a new list and never in that of
// the plain line beside it (SetList.fresh).
import type { AnchorId } from "@agentic-office/types";
import type { BaseEntry, BaseView } from "./base.ts";
import { tagOf, type ListFields } from "./block.ts";
import { clauseLike } from "./clause-like.ts";
import { LIKE } from "./faces.ts";
import { likeOf } from "./like.ts";
import { itemLike, listPlan, startFields, type ListPlan } from "./list-plan.ts";
import type { BlockLine } from "./line.ts";
import { kindOfLabel, sameForm, tagKind, type ListKind } from "./lists.ts";
import { placementOf } from "./placements.ts";
import type { Entry, Seq } from "./seq.ts";

export interface NewItem {
  /** The block the new one copies. */
  readonly like: AnchorId | null;
  /** The set_list it takes once made; null where it copies its list. */
  readonly set: ListFields | null;
  /** The style its tag names, where the block it copies has another. */
  readonly style: string | null;
}

/** What a sequence's new items are made from: its lines, and the blocks its save takes out. */
export interface ItemsIn {
  readonly view: BaseView;
  readonly seq: Seq;
  readonly deleted: readonly BaseEntry[];
}

const styleIn = (view: BaseView, a: AnchorId | null): string | null => {
  const b = a === null ? undefined : view.entries.get(a)?.block;
  return b !== undefined && "style" in b ? b.style : null;
};
const labelIn = (view: BaseView, a: AnchorId): string | null => {
  const b = view.entries.get(a)?.block;
  return b?.kind === "list_item" ? (b.list?.label ?? null) : null;
};
const sameStyle = (a: string | null, b: string | null): boolean =>
  a?.toLowerCase() === b?.toLowerCase();

const listOf = (b: BaseEntry | null | undefined): number | null =>
  b?.block.kind === "list_item" ? (b.block.list?.listId ?? null) : null;

/**
 * Whether a new item line may copy item `b`, which the save takes out: a bullet any bullet, one typed 1. an item of a
 * list numbered so none of whose items stays.
 */
function takes(w: ItemsIn, e: Entry | undefined, b: BaseEntry): boolean {
  const label = b.block.kind === "list_item" ? (b.block.list?.label ?? null) : null;
  if ((e?.kind ?? "bullet") === "bullet") return kindOfLabel(label) === "bullet";
  if (e?.numbers !== undefined || !sameForm("1.", label)) return false;
  return !w.seq.entries.some((x) => listOf(x.base ?? x.from) === listOf(b));
}

/**
 * The nearest item of `level` the save takes out that the new line `k` may copy, of style `tag` when it names one:
 * `here`, only one that stood where the line stands, between the lines it stands between.
 */
function goneItem(
  w: ItemsIn,
  k: number,
  level: number,
  here: boolean,
  tag: string | null = null,
): AnchorId | null {
  const { entries } = w.seq;
  const above = entries.slice(0, k).findLast((e) => e.base !== null)?.base?.order ?? -1;
  const below = entries.slice(k + 1).find((e) => e.base !== null)?.base?.order ?? Infinity;
  const far = (b: BaseEntry): number => Math.abs(b.order - above - 0.5);
  const fit = w.deleted.filter(
    (b) =>
      b.block.kind === "list_item" &&
      b.block.inCell === null &&
      (b.block.list?.level ?? 0) === level - 1 &&
      (tag === null || sameStyle(b.block.style, tag)) &&
      (!here || (b.order > above && b.order < below)) &&
      takes(w, entries[k], b),
  );
  return [...fit].sort((a, b) => far(a) - far(b))[0]?.anchor ?? null;
}

/** The nearest bulleted item of `level` in style `tag`, one the save takes out last. */
function taggedBullet(w: ItemsIn, k: number, level: number, tag: string): AnchorId | null {
  let best: { readonly anchor: AnchorId; readonly d: number } | null = null;
  for (const [j, e] of w.seq.entries.entries()) {
    const b = e.base?.block ?? e.from?.block;
    if (b?.kind !== "list_item" || b.inCell !== null || (b.list?.level ?? 0) !== level - 1) continue;
    if (kindOfLabel(b.list?.label ?? null) !== "bullet" || !sameStyle(b.style, tag)) continue;
    const d = Math.abs(j - k);
    if (best === null || d < best.d) best = { anchor: b.anchor, d };
  }
  return best?.anchor ?? goneItem(w, k, level, false, tag);
}

/** The item a new line's tag has it copy in place of `item`, whose style it is not; null: it starts a list. */
function ofTag(w: ItemsIn, k: number, level: number, item: AnchorId, tag: string): AnchorId | null {
  const kind = kindOfLabel(labelIn(w.view, item));
  const asked = tagKind(tag);
  const other = asked !== null && asked !== kind;
  if (kind === "number" && !other) return item;
  if (asked === "number") return null;
  return taggedBullet(w, k, level, tag) ?? (other ? null : item);
}

/** The item a new line copies, in its list, by its plan and its tag; null: it starts a list or joins a new one. */
function copiedItem(w: ItemsIn, k: number, level: number, tag: string | null, plan: ListPlan) {
  const e = w.seq.entries[k];
  const like = "like" in plan ? plan.like : null;
  const bare = (e?.kind ?? "bullet") === "bullet" && e?.outline === undefined;
  // A bullet written in place of one is an item of its list, not of a numbered list beside it or a bulleted one away.
  const beside = itemLike(w.seq.entries, k, level, true);
  const bulleted = beside !== null && kindOfLabel(labelIn(w.view, beside)) === "bullet";
  const here = bare && !bulleted ? goneItem(w, k, level, true) : null;
  const opens = "start" in plan || "after" in plan;
  const item =
    here ?? like ?? (opens && e?.outline === undefined ? goneItem(w, k, level, false) : null);
  if (item === null || tag === null || sameStyle(styleIn(w.view, item), tag)) return item;
  return ofTag(w, k, level, item, tag);
}

/** The set_list of an item that copies none, by its plan: see newItem. `slot`: each new block's index, by entry. */
function listFields(
  seq: Seq,
  k: number,
  level: number,
  plan: ListPlan,
  slot: ReadonlyMap<number, number>,
): ListFields | null {
  const e = seq.entries[k];
  // A clause number typed under a numbered line joins its list; a level the list lacks numbers as it was typed.
  const form = e?.outline?.form;
  const typed = form === undefined ? {} : { form };
  const at = { level: level - 1 };
  const made = (j: number): AnchorId | undefined => {
    const i = slot.get(j);
    return i === undefined ? undefined : (`@${i}` as AnchorId);
  };
  if ("join" in plan) return { like: plan.join, ...at, ...typed };
  if ("joinNew" in plan) {
    const heading = made(plan.joinNew);
    return heading === undefined ? null : { like: heading, ...at, ...typed };
  }
  if ("start" in plan) return startFields(plan, level);
  const kind: ListKind = e?.kind ?? "bullet";
  const like = "after" in plan ? (seq.entries[plan.after]?.base?.anchor ?? made(plan.after)) : undefined;
  return like === undefined ? { kind, ...at } : { like, ...at };
}

/**
 * A new item line's block: the item it copies when it joins a list the document has or had, else the plain paragraph
 * it copies and the set_list its new block takes once it exists, by "@" and its block's index.
 */
export function newItem(
  w: ItemsIn,
  k: number,
  line: BlockLine,
  level: number,
  slot: ReadonlyMap<number, number>,
): NewItem {
  const { entries } = w.seq;
  const named = line.meta.some((m) => LIKE.test(m)) ? likeOf(entries, k, line) : null;
  const tag = tagOf(placementOf(line.meta) === null ? line.meta : line.meta.slice(2));
  const plan = listPlan(entries, k, level, true);
  const own = named ?? copiedItem(w, k, level, tag, plan);
  const clause = own === null && line.marker?.m === "item" ? clauseLike(w.seq, k, tag) : null;
  const like =
    own ??
    clause?.anchor ??
    likeOf(entries, k, { meta: [], marker: null, label: null, text: [] });
  const style = tag === null || sameStyle(styleIn(w.view, like), tag) ? null : tag;
  if (own !== null || clause?.inPlace === true) return { like, set: null, style };
  // The tag's own list has another kind than the item the plan found: the line starts one, from 1.
  const kind = entries[k]?.kind ?? "bullet";
  const opens: ListPlan = "like" in plan ? { start: kind } : plan;
  const set = listFields(w.seq, k, level, opens, slot);
  if (set === null) return { like, set, style };
  // Under a tag that names a numbering style the list is a new one, not the style's, whose other items it would count.
  if (tag !== null)
    return {
      like,
      set: set.kind === "number" && set.outline === undefined ? { numbers: "1.", ...set } : set,
      style: tag,
    };
  const fresh = entries[k]?.outline === undefined && entries[k]?.lettered === undefined;
  return { like, set: fresh ? { ...set, fresh } : set, style };
}
