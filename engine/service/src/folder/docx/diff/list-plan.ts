// How a line that becomes a list item, or a new item line, joins a list: that of an item of its own run of item lines,
// for a typed number one of its form, never an earlier, unrelated list but one its typed number goes on from; the
// document's nearest bullets; that of the numbered line it stands under; the one its run's first line starts; or a new one.
import type { ProjectedBlock } from "@agentic-office/contracts";
import type { AnchorId } from "@agentic-office/types";
import { bareNumberLike } from "./bare-number.ts";
import type { ListFields } from "./block.ts";
import { headingLike } from "./heading-like.ts";
import { beside, blockOf, isItemLine, itemAbove, levelOf, outward, runOf } from "./item-lines.ts";
import { carriesOn, followsOn, kindOfLabel, opensAs, sameForm, type ListKind } from "./lists.ts";
import type { Entry } from "./seq.ts";

/**
 * Whether item line `e`, as written, joins a list whose item shows `label`: a "- " line any list, as it is how every
 * item reads, but for an item leaving a numbered list for bullets (`reform`); a numbered line only one numbered in its
 * typed form, "1." for a bare number, so a typed number never joins bullets or a list of another form.
 */
function fits(e: Entry | undefined, label: string | null): boolean {
  if (e?.reform === true && e.kind === "bullet") return kindOfLabel(label) === "bullet";
  return (e?.kind ?? "bullet") === "bullet" || sameForm(e?.numbers ?? "1.", label);
}

/**
 * An item of `level` in the line's run whose list it joins: none that leaves its list (`reform`), and for a line typed
 * with a number only one whose list is numbered in that form (fits).
 */
export function itemLike(
  seq: readonly Entry[],
  index: number,
  level: number,
  moved: boolean,
): AnchorId | null {
  const [start, end] = runOf(seq, index, (k) => isItemLine(seq[k]));
  const run = seq.slice(start, end + 1);
  for (const k of outward(run.length, index - start, index === start)) {
    const b = run[k]?.reform === true ? undefined : blockOf(run[k], moved);
    if (b?.kind !== "list_item" || b.inCell !== null || (b.list?.level ?? 0) !== level - 1)
      continue;
    if (fits(seq[index], b.list?.label ?? null)) return b.anchor;
  }
  return null;
}

/**
 * The bulleted item whose list a new "- " line stays in where the save makes the items beside it a numbered list by the
 * numbers typed before their words: it is written as they were and not as they are. null for none beside it, and where
 * they are written "- ⟨1.⟩", since a new item of theirs is written "- " too.
 */
function leftByNumbers(seq: readonly Entry[], index: number, level: number): AnchorId | null {
  const e = seq[index];
  if (e?.base !== null || e.from !== undefined || (e.kind ?? "bullet") !== "bullet") return null;
  const [start, end] = runOf(seq, index, (k) => isItemLine(seq[k]));
  const run = seq.slice(start, end + 1);
  for (const k of outward(run.length, index - start, index === start)) {
    const x = run[k];
    const b = blockOf(x, false);
    if (b?.kind !== "list_item" || (b.list?.level ?? 0) !== level - 1) continue;
    const turned = x?.reform === true && x.kind === "number" && x.shown !== true;
    return turned && kindOfLabel(b.list?.label ?? null) === "bullet" ? b.anchor : null;
  }
  return null;
}

/** How a line that becomes an item joins a list. */
export type ListPlan =
  /** The list of an item the document has. */
  | { readonly like: AnchorId }
  /** A new list of this kind, which the line starts, numbered as its typed number or outline when it has one. */
  | { readonly start: ListKind; readonly numbers?: string; readonly outline?: readonly string[] }
  /** The new list the run's first such line starts: that line's entry. */
  | { readonly after: number }
  /** The list of a line the document has, at the line's own level (outline.ts). */
  | { readonly join: AnchorId }
  /** The list of a new heading of the line's run, by its entry, at the line's own level (outline.ts). */
  | { readonly joinNew: number };

/** The nearest bulleted item of the document at this level, by distance from `index`. */
function bulletLike(
  seq: readonly Entry[],
  index: number,
  level: number,
  moved: boolean,
): AnchorId | null {
  for (const k of outward(seq.length, index, false)) {
    const b = seq[k]?.reform === true ? undefined : blockOf(seq[k], moved);
    if (b?.kind !== "list_item" || b.inCell !== null || (b.list?.level ?? 0) !== level - 1)
      continue;
    if (kindOfLabel(b.list?.label ?? null) === "bullet") return b.anchor;
  }
  return null;
}

/** An item the document has outside a table, by the list it is in. */
interface Listed {
  readonly anchor: AnchorId;
  readonly list: number;
  readonly numbered: boolean;
}

/**
 * The item whose numbered list goes on in a new run of "- " lines right under a heading, as where paragraphs count on
 * through all parts: the nearest numbered item of this level above, where the nearest one below is of the same list
 * and no other list stands between, or where that list begins the parts before and after. "- • " and "- ⟨•⟩ " ask for a
 * bullet.
 */
function goesThrough(seq: readonly Entry[], index: number, level: number, moved: boolean): AnchorId | null {
  const blockLine = (k: number) => {
    const line = seq[k]?.line;
    return line?.kind === "block" ? line : null;
  };
  if (seq[index]?.bullet === true || kindOfLabel(blockLine(index)?.label ?? null) === "bullet") return null;
  const isHeading = (k: number): boolean => blockLine(k)?.marker?.m === "heading";
  const itemAt = (k: number): Listed | null => {
    const b = seq[k]?.reform === true ? undefined : blockOf(seq[k], moved);
    if (b?.kind !== "list_item" || b.inCell !== null || b.list?.level !== level - 1) return null;
    return { anchor: b.anchor, list: b.list.listId, numbered: kindOfLabel(b.list.label) === "number" };
  };
  const [start, end] = runOf(seq, index, (k) => isItemLine(seq[k]));
  const top = beside(seq, start, -1);
  if (!isHeading(top)) return null;
  const up = [...Array(top).keys()].reverse();
  const down = [...seq.keys()].slice(end + 1);
  const sides = [up, down];
  const [above, below] = sides.map((side) => side.map(itemAt).find((b) => b?.numbered === true));
  if (above == null || above.list !== below?.list) return null;
  const nearest = sides.map((side) => side.map(itemAt).find((b) => b !== null));
  /** What stands first under the nearest heading on each side that has words of its own. */
  const first = sides.map((side) => {
    const head = side.find((k) => isHeading(k) && !isHeading(beside(seq, k, 1)));
    return head === undefined ? null : itemAt(beside(seq, head, 1));
  });
  return [nearest, first].some((two) => two.every((b) => b?.list === above.list)) ? above.anchor : null;
}

/** The list of the document a line stands in, null for one the save makes, and its level there from 0; null for neither. */
function placeIn(
  seq: readonly Entry[],
  k: number,
  moved: boolean,
): { readonly list: number | null; readonly level: number } | null {
  const e = seq[k];
  const of = (b: ProjectedBlock | undefined) =>
    b !== undefined && "list" in b && b.list !== null && b.inCell === null
      ? { list: b.list.listId, level: b.list.level }
      : null;
  const listed = (a: AnchorId | null) =>
    a === null ? null : of(blockOf(seq.find((x) => blockOf(x, true)?.anchor === a), true));
  const own = e?.reform === true ? undefined : blockOf(e, moved);
  if (own !== undefined) return of(own);
  if (e?.line.kind !== "block" || e.line.marker === null) return null;
  const { marker } = e.line;
  if (marker.m === "heading" && e.outline === undefined)
    return listed(headingLike(seq, k, marker.level, e.line.label));
  const plan = listPlan(seq, k, levelOf(e), moved);
  if ("like" in plan) return listed(plan.like);
  const level = (e.outline?.level ?? marker.level) - 1;
  if ("joinNew" in plan) return { list: placeIn(seq, plan.joinNew, moved)?.list ?? null, level };
  return { list: "join" in plan ? (listed(plan.join)?.list ?? null) : null, level };
}

/** Whether the item line `e` may be the first of a level whose items show `label`: "- (a) …" beside ⟨(c)⟩, or "- …" alone. */
function opens(e: Entry | undefined, label: string | null): boolean {
  if (e?.line.kind !== "block" || e.bullet === true || kindOfLabel(label) !== "number") return false;
  const typed = e.typed ?? e.line.label;
  return typed === null || opensAs(typed, label);
}

/**
 * The item of the document that a line of `level` under a numbered line copies, where that line's list has numbered
 * items of the level: "  - (a) …", or "  - …" alone, under a new "# 5. Recording", as ⟨(a)⟩ stands under the document's
 * own ⟨4.⟩. The list starts the level again there, so the line is one of its items and starts no list. null where the
 * list would go on from an item between the two lines.
 */
function startsAgain(
  seq: readonly Entry[],
  index: number,
  level: number,
  moved: boolean,
): AnchorId | null {
  const beside = new Set<number | null>();
  for (let k = index - 1; k >= 0; k--) {
    const fresh = blockOf(seq[k], moved) === undefined;
    if (fresh && levelOf(seq[k]) === level) return null;
    if (fresh && levelOf(seq[k]) > level) continue;
    const over = placeIn(seq, k, moved);
    if (over === null || over.level > level - 1) continue;
    if (over.level === level - 1) {
      beside.add(over.list);
      continue;
    }
    if (over.list === null || beside.has(over.list)) return null;
    for (const j of outward(seq.length, index, false)) {
      const b = seq[j]?.reform === true ? undefined : blockOf(seq[j], moved);
      if (b?.kind !== "list_item" || b.inCell !== null || b.list?.listId !== over.list) continue;
      if (b.list.level === level - 1 && opens(seq[index], b.list.label)) return b.anchor;
    }
    return null;
  }
  return null;
}

/**
 * How the item line at `index` joins a list, a numbered line only one of its form (fits) or, typed a bare "1.", the
 * one it stands in (bareNumberLike). One typed with a number joins the list of the nearest item of its level and form
 * above it (typedPlan). Otherwise: an item of its level in its own run of item lines; else, for a "- " line, the list
 * such an item leaves for numbers (leftByNumbers); else the item over it that the save sets to its level
 * (shiftedAbove); else, for a "- " line right under a heading, the numbered list that goes through all parts
 * (goesThrough); else, for a bulleted line, the document's nearest bulleted item of that level, which looks the same
 * wherever it is; else an item of the list of the numbered line it stands under (startsAgain); else the new list that
 * the run's first line becoming an item starts, a line the document has before a new one. `moved`: a new block, which
 * copies its like in the save that deletes a moved block, joins a moved item's own list too.
 */
export function listPlan(
  seq: readonly Entry[],
  index: number,
  level: number,
  moved = false,
): ListPlan {
  // A line a clause number made a line of an outline takes the outline's list (outline.ts).
  const outlined = seq[index]?.outline?.plan;
  if (outlined !== undefined) return outlined;
  // A line numbered by hand under an item is made in that item's list (lettered.ts).
  const under = seq[index]?.lettered?.after;
  if (under !== undefined) return joined(seq, under, level, moved);
  const kind = seq[index]?.kind ?? "bullet";
  const numbers = kind === "number" ? seq[index]?.numbers : undefined;
  const typed = numbers === undefined ? null : typedPlan(seq, index, level, numbers, moved);
  if (typed !== null) return typed;
  const own = itemLike(seq, index, level, moved) ?? leftByNumbers(seq, index, level);
  if (own !== null) return { like: own };
  const bare = bareNumberLike(seq, index, level, moved);
  if (bare !== null) return bare;
  const shifted = shiftedAbove(seq, index, level, moved);
  if (shifted !== null) return { join: shifted };
  const through = kind === "bullet" ? goesThrough(seq, index, level, moved) : null;
  if (through !== null) return { like: through };
  const bullet = kind === "bullet" ? bulletLike(seq, index, level, moved) : null;
  if (bullet !== null) return { like: bullet };
  const again = startsAgain(seq, index, level, moved);
  if (again !== null) return { like: again };
  const run = (
    numbers === undefined ? itemRun(seq, index, level, moved) : formRun(seq, index, level, numbers)
  ).filter((k) => k === index || turnsWith(seq[k], seq[index]));
  const first = run.find((k) => seq[k]?.base !== null) ?? run[0] ?? index;
  if (first !== index) return viaFirst(seq, first, index, moved);
  const from = numbers ?? (underBullet(seq, index, moved) ? "1." : undefined);
  return from === undefined ? { start: kind } : { start: kind, numbers: from };
}

/** Whether a line typed "1. " stands one level in under a bullet, whose list has bullets there too and no numbers. */
function underBullet(seq: readonly Entry[], index: number, moved: boolean): boolean {
  const e = seq[index];
  if (e?.kind !== "number") return false;
  let k = beside(seq, index, -1);
  while (isItemLine(seq[k]) && levelOf(seq[k]) >= levelOf(e)) k = beside(seq, k, -1);
  return isItemLine(seq[k]) && kindOfLabel(listedAs(seq[k], moved)) === "bullet";
}

/**
 * Whether an item that leaves its list for one of the other kind (`reform`) may start that list with line `e` of its
 * run: not with an item that stays in its own list, as a numbered item over bullets made of the ones under it, nor with
 * one of another kind. Any other line may.
 */
const turnsWith = (e: Entry | undefined, item: Entry | undefined): boolean =>
  item?.reform !== true ||
  (e?.kind === item.kind && (e?.reform === true || e?.base?.block.kind !== "list_item"));

/** The kind a new item line was typed as: a number, a bullet sign, or null for a bare "- ", which any list takes. */
const typedKind = (e: Entry | undefined): ListKind | null =>
  e?.kind === "number" ? "number" : e?.bullet === true ? "bullet" : null;

/**
 * How the item line at `index` joins a list through its run's first line `first`. Under a new line typed as another
 * kind, a bullet under a number or a number under a bullet, it starts a list of its own kind, numbered as typed ("1."
 * one level in too, where Word's list would letter it); under a new line that joins the list another new line starts,
 * it joins that one; under one of its level that copies an item of the document, it copies that item too.
 */
function viaFirst(seq: readonly Entry[], first: number, index: number, moved: boolean): ListPlan {
  const head = seq[first];
  if (head?.base !== null) return { after: first };
  const kind = typedKind(seq[index]);
  if (kind === "bullet" && head?.kind === "number") return { start: kind };
  if (kind === "number" && head?.kind !== "number")
    return { start: kind, numbers: seq[index]?.numbers ?? "1." };
  const up = listPlan(seq, first, levelOf(head), moved);
  const same = "like" in up && levelOf(head) === levelOf(seq[index]);
  return same || "after" in up ? up : { after: first };
}

/**
 * The list a line typed with a number joins: that of the nearest item of its level and form above it, in its run of
 * item lines (deeper ones passed over) or, away from it, one the document has, where the typed number goes on from
 * that item's (3. after 2. or, right under it, Clause 2:), as that list numbers it there; else a list it starts at its
 * number. null where neither its run nor the body above holds such an item, nor its run an item of its level.
 */
function typedPlan(
  seq: readonly Entry[],
  index: number,
  level: number,
  numbers: string,
  moved: boolean,
): ListPlan | null {
  const above = itemAbove(seq, index, level);
  const typed = seq[index]?.typed ?? numbers;
  const near =
    above !== null && sameForm(numbers, numberOf(seq[above], moved))
      ? above
      : formAbove(seq, index, level, numbers, moved);
  const on =
    above !== null && carriesOn(numberOf(seq[above], moved), typed)
      ? above
      : near !== null && followsOn(numberOf(seq[near], moved), typed)
        ? near
        : null;
  if (on === null) return above === null ? null : { start: "number", numbers };
  const p = joined(seq, on, level, moved);
  // New lines over the first item the document has are in the list that item starts, at the number of the top one.
  return "after" in p && p.after === index ? { start: "number", numbers: topNumber(seq, index, level) } : p;
}

/** The number typed on the first of the item lines of `level` that count on to the one at `index`. */
function topNumber(seq: readonly Entry[], index: number, level: number): string {
  const [own, above] = [seq[index]?.typed ?? "1.", itemAbove(seq, index, level)];
  return above !== null && followsOn(seq[above]?.typed ?? null, own) ? topNumber(seq, above, level) : own;
}

/**
 * The nearest item line of `level` above `index` numbered in the form of `numbers`: in the line's run of item lines
 * any, away from it only an item the document has outside a table, since a new line there is another insert's, whose
 * list this one cannot name; null for none.
 */
function formAbove(
  seq: readonly Entry[],
  index: number,
  level: number,
  numbers: string,
  moved: boolean,
): number | null {
  const [run] = runOf(seq, index, (k) => isItemLine(seq[k]));
  for (let k = index - 1; k >= 0; k--) {
    if (!isItemLine(seq[k]) || levelOf(seq[k]) !== level) continue;
    if (!sameForm(numbers, numberOf(seq[k], moved))) continue;
    const b = seq[k]?.reform === true ? undefined : blockOf(seq[k], moved);
    return k >= run || (b?.kind === "list_item" && b.inCell === null) ? k : null;
  }
  return null;
}

/** The item just above `index` of `level` as its line now has it, at another level in the document; null for none. */
function shiftedAbove(
  seq: readonly Entry[],
  index: number,
  level: number,
  moved: boolean,
): AnchorId | null {
  const e = seq[itemAbove(seq, index, level) ?? -1];
  const b = e?.reform === true ? undefined : blockOf(e, moved);
  return b?.kind === "list_item" && b.inCell === null && fits(seq[index], b.list?.label ?? null)
    ? b.anchor
    : null;
}

/** The number an item line shows: the one typed on it, else its list's label in the document. */
export function numberOf(e: Entry | undefined, moved: boolean): string | null {
  if (e?.typed !== undefined) return e.typed;
  if (e?.reform === true && e.kind === "bullet") return "•";
  const b = blockOf(e, moved);
  return b?.kind === "list_item" ? (b.list?.label ?? null) : null;
}

/** The list a line joins by going on from the item line `above`: the document's list it is in, else the one it starts. */
function joined(seq: readonly Entry[], above: number, level: number, moved: boolean): ListPlan {
  const b = seq[above]?.reform === true ? undefined : blockOf(seq[above], moved);
  if (b?.kind === "list_item" && b.inCell === null) return { like: b.anchor };
  const p = listPlan(seq, above, level, moved);
  return "start" in p ? { after: above } : p;
}

/**
 * The indexes of the run of item lines around `index` whose new list the line joins: for a numbered line, an item line
 * of its level that lists as bullets or in another form (fits) ends it, and so does a bullet it stands under, as the
 * list the line starts is not that line's.
 */
function itemRun(seq: readonly Entry[], index: number, level: number, moved: boolean): number[] {
  const over = (k: number): boolean =>
    seq[index]?.kind === "number" && kindOfLabel(listedAs(seq[k], moved)) === "bullet";
  const holds = (k: number): boolean => {
    if (!isItemLine(seq[k]) || levelOf(seq[k]) > level) return isItemLine(seq[k]);
    return levelOf(seq[k]) < level ? !over(k) : fits(seq[index], listedAs(seq[k], moved));
  };
  const [start, end] = runOf(seq, index, holds);
  return [...Array(end - start + 1).keys()].map((k) => start + k).filter((k) => isItemLine(seq[k]));
}

/** The number or bullet an item line lists under: the one it shows (numberOf), else as a new line it was written. */
const listedAs = (e: Entry | undefined, moved: boolean): string | null =>
  numberOf(e, moved) ?? e?.outline?.form ?? (e?.kind === "number" ? "1." : "•");

/**
 * The item lines of `level` around `index` typed in the form of `numbers`, deeper items between them passed over:
 * one list in that form, which another form or a shallower line ends.
 */
function formRun(seq: readonly Entry[], index: number, level: number, numbers: string): number[] {
  const inForm = (k: number): boolean => {
    const e = seq[k];
    return levelOf(e) === level && e?.numbers !== undefined && sameForm(numbers, e.numbers);
  };
  const passes = (k: number): boolean => inForm(k) || levelOf(seq[k]) > level;
  const [start, end] = runOf(seq, index, passes);
  return [...Array(end - start + 1).keys()].map((k) => start + k).filter(inForm);
}

/** set_list's fields for a line that starts a new list at `level` (from 1). */
export const startFields = (
  p: Extract<ListPlan, { readonly start: ListKind }>,
  level: number,
): ListFields => ({
  kind: p.start,
  level: level - 1,
  ...(p.numbers === undefined ? {} : { numbers: p.numbers }),
  ...(p.outline === undefined ? {} : { outline: p.outline }),
});
