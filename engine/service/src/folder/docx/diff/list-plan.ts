// How a line that becomes a list item, or a new item line, joins a list: that of an item of its own run of item lines,
// for a typed number one of its form, never an earlier, unrelated list but one its typed number goes on from; the
// document's nearest bullets; the one its run's first line starts; or a new one.
import type { AnchorId } from "@agentic-office/types";
import type { ListFields } from "./block.ts";
import { carriesOn, followsOn, kindOfLabel, sameForm, type ListKind } from "./lists.ts";
import type { Entry } from "./seq.ts";

/** Entries' indexes from `index` outward: one direction, then the other. */
export function* outward(length: number, index: number, below: boolean): Generator<number> {
  const down = [...Array(Math.max(0, length - index - 1)).keys()].map((k) => index + 1 + k);
  const up = [...Array(index).keys()].map((k) => index - 1 - k);
  yield* below ? [...down, ...up] : [...up, ...down];
}

/** The block a line stands for: its base, or with `moved` a moved line's own block, whose list a new item joins too. */
const blockOf = (e: Entry | undefined, moved: boolean) =>
  e?.base?.block ?? (moved ? e?.from?.block : undefined);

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
  const isItem = (e: Entry | undefined): boolean =>
    e?.line.kind === "block" && e.line.marker?.m === "item";
  let start = index;
  while (isItem(seq[start - 1])) start--;
  let end = index;
  while (isItem(seq[end + 1])) end++;
  const run = seq.slice(start, end + 1);
  for (const k of outward(run.length, index - start, index === start)) {
    const b = run[k]?.reform === true ? undefined : blockOf(run[k], moved);
    if (b?.kind !== "list_item" || b.inCell !== null || (b.list?.level ?? 0) !== level - 1)
      continue;
    if (fits(seq[index], b.list?.label ?? null)) return b.anchor;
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

export const isItemLine = (e: Entry | undefined): boolean =>
  e?.line.kind === "block" && e.line.marker?.m === "item";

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

/**
 * How the item line at `index` joins a list, a numbered line only one of its form (fits). One typed with a number
 * joins the list of the nearest item of its level and form above it (typedPlan). Otherwise: an item of its level in
 * its own run of item lines; else the item over it that the save sets to its level (shiftedAbove); else, for a bulleted
 * line, the document's nearest bulleted item of that level, which looks the same wherever it is; else the new list
 * that the run's first line becoming an item starts, a line the document has before a new one. `moved`: a new block,
 * which copies its like in the save that deletes a moved block, joins a moved item's own list too.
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
  const own = itemLike(seq, index, level, moved);
  if (own !== null) return { like: own };
  const shifted = shiftedAbove(seq, index, level, moved);
  if (shifted !== null) return { join: shifted };
  const bullet = kind === "bullet" ? bulletLike(seq, index, level, moved) : null;
  if (bullet !== null) return { like: bullet };
  const run = (
    numbers === undefined ? itemRun(seq, index, level, moved) : formRun(seq, index, level, numbers)
  ).filter((k) => k === index || turnsWith(seq[k], seq[index]));
  const first = run.find((k) => seq[k]?.base !== null) ?? run[0] ?? index;
  if (first !== index) return viaFirst(seq, first, index, moved);
  return numbers === undefined ? { start: kind } : { start: kind, numbers };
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
 * it joins that one.
 */
function viaFirst(seq: readonly Entry[], first: number, index: number, moved: boolean): ListPlan {
  const head = seq[first];
  if (head?.base !== null) return { after: first };
  const kind = typedKind(seq[index]);
  if (kind === "bullet" && head?.kind === "number") return { start: kind };
  if (kind === "number" && head?.kind !== "number")
    return { start: kind, numbers: seq[index]?.numbers ?? seq[index]?.typed ?? "1." };
  const up = listPlan(seq, first, levelOf(head), moved);
  return "after" in up ? up : { after: first };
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
  if (above !== null && carriesOn(numberOf(seq[above], moved), typed))
    return joined(seq, above, level, moved);
  const near =
    above !== null && sameForm(numbers, numberOf(seq[above], moved))
      ? above
      : formAbove(seq, index, level, numbers, moved);
  if (near !== null && followsOn(numberOf(seq[near], moved), typed))
    return joined(seq, near, level, moved);
  return above === null ? null : { start: "number", numbers };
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
  let run = index;
  while (isItemLine(seq[run - 1])) run--;
  for (let k = index - 1; k >= 0; k--) {
    if (!isItemLine(seq[k]) || levelOf(seq[k]) !== level) continue;
    if (!sameForm(numbers, numberOf(seq[k], moved))) continue;
    const b = seq[k]?.reform === true ? undefined : blockOf(seq[k], moved);
    return k >= run || (b?.kind === "list_item" && b.inCell === null) ? k : null;
  }
  return null;
}

/** The item line of `level` just above `index` in its run of item lines, deeper ones passed over; null for none. */
function itemAbove(seq: readonly Entry[], index: number, level: number): number | null {
  for (let k = index - 1; isItemLine(seq[k]); k--) {
    const at = levelOf(seq[k]);
    if (at < level) return null;
    if (at === level) return k;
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
 * of its level that lists as bullets or in another form (fits) ends it, as the list the line starts is not that line's.
 */
function itemRun(seq: readonly Entry[], index: number, level: number, moved: boolean): number[] {
  const holds = (k: number): boolean =>
    isItemLine(seq[k]) &&
    (levelOf(seq[k]) !== level || fits(seq[index], listedAs(seq[k], moved)));
  let start = index;
  while (holds(start - 1)) start--;
  let end = index;
  while (holds(end + 1)) end++;
  return [...Array(end - start + 1).keys()].map((k) => start + k);
}

/** The number or bullet an item line lists under: the one it shows (numberOf), else as a new line it was written. */
const listedAs = (e: Entry | undefined, moved: boolean): string | null =>
  numberOf(e, moved) ?? e?.outline?.form ?? (e?.kind === "number" ? "1." : "•");

export const levelOf = (e: Entry | undefined): number =>
  e?.line.kind === "block" && e.line.marker?.m === "item" ? e.line.marker.level : 0;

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
  let start = index;
  for (let k = index - 1; k >= 0 && passes(k); k--) if (inForm(k)) start = k;
  let end = index;
  for (let k = index + 1; k < seq.length && passes(k); k++) if (inForm(k)) end = k;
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
