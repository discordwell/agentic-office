// Which block a new line copies (`like` by kind): an item an item of the list it joins (listPlan), for a typed number
// one of its form, as a rule the nearest such item of its level in its own run of item lines, below when the line
// opens the run, else above, so it never joins an earlier, unrelated list but one its typed number goes on from; a
// heading the nearest heading of its level; an equation alone on its line the nearest such
// line, whole; a plain line the nearest plain block above with the same tag, else below. A new table copies the
// nearest table above, else below, or the nearest that shows the style its line names; a new row's model is
// row-model.ts's.
import type { InlineToken } from "@agentic-office/contracts";
import { isEquation } from "@agentic-office/contracts/marks";
import type { AnchorId, NewBlock } from "@agentic-office/types";
import { FACTS, tagOf, type ListFields } from "./block.ts";
import { LIKE } from "./faces.ts";
import type { BlockParts } from "./line.ts";
import { carriesOn, followsOn, kindOfLabel, sameForm, type ListKind } from "./lists.ts";
import type { Entry } from "./seq.ts";
import { tableTag } from "./table-tag.ts";
import { TABLE_LOOK } from "../parse/table-words.ts";

/** Entries' indexes from `index` outward: one direction, then the other. */
function* outward(length: number, index: number, below: boolean): Generator<number> {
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

function headingLike(seq: readonly Entry[], index: number, level: number): AnchorId | null {
  let best: { readonly anchor: AnchorId; readonly d: number } | null = null;
  seq.forEach((e, k) => {
    const b = e.base?.block;
    if (k === index || b?.kind !== "heading" || b.headingLevel !== level) return;
    const d = Math.abs(k - index) + (k > index ? 0.5 : 0);
    if (best === null || d < best.d) best = { anchor: b.anchor, d };
  });
  return (best as { readonly anchor: AnchorId } | null)?.anchor ?? null;
}

/**
 * `clean`: only a paragraph with words whose line shows no fact, so the copy carries no hand-set look the new line
 * lacks and no empty paragraph's spacing.
 */
function plainLike(
  seq: readonly Entry[],
  index: number,
  tag: string | null,
  clean: boolean,
): AnchorId | null {
  for (const k of outward(seq.length, index, false)) {
    const e = seq[k];
    const b = e?.base?.block;
    if (e?.base?.line.kind !== "block" || b?.kind !== "paragraph" || b.inCell !== null) continue;
    const meta = e.base.line.meta;
    const bare = meta.some((m) => FACTS.has(m)) || b.text.trim() === "";
    if (tagOf(meta) === tag && !(clean && bare)) return b.anchor;
  }
  return null;
}

/** True when a line's words are one equation alone: a display equation (core ops/equation-copy.ts). */
export const isEquationLine = (text: readonly InlineToken[]): boolean => {
  const shown = text.filter((t) => !(t.t === "text" && t.text.trim() === ""));
  const only = shown[0];
  return shown.length === 1 && only?.t === "atom" && isEquation(only.token);
};

/** The nearest paragraph, above else below, whose line is one equation alone, for its paragraph's look. */
function equationLike(seq: readonly Entry[], index: number): AnchorId | null {
  for (const k of outward(seq.length, index, false)) {
    const e = seq[k];
    const b = e?.base?.block;
    if (e?.base?.line.kind !== "block" || b?.kind !== "paragraph" || b.inCell !== null) continue;
    if (isEquationLine(e.base.line.text)) return b.anchor;
  }
  return null;
}

/** The line a new line's [like {anchor}] names, when it is a text line of the base. */
function namedLike(seq: readonly Entry[], p: BlockParts): AnchorId | null {
  const named = p.meta.map((m) => LIKE.exec(m)?.[1]).find((a) => a !== undefined);
  const b = seq.find((e) => e.base?.anchor === named)?.base?.block;
  return b !== undefined && "text" in b ? b.anchor : null;
}

/**
 * The block a new line of these parts at `index` of its sequence copies, or null: no_model_block. A line that names
 * one with [like {anchor}] copies it; an item an item of the list it joins (listPlan); a plain line of one equation
 * alone the nearest such line, whole (walk.ts); any other plain line the nearest paragraph of its tag with no hand-set
 * look, else the nearest of its tag.
 */
export function likeOf(seq: readonly Entry[], index: number, p: BlockParts): AnchorId | null {
  const named = namedLike(seq, p);
  if (named !== null) return named;
  const equation =
    p.marker === null && tagOf(p.meta) === null && isEquationLine(p.text)
      ? equationLike(seq, index)
      : null;
  if (equation !== null) return equation;
  if (p.marker?.m === "item") {
    const plan = listPlan(seq, index, p.marker.level, true);
    return "like" in plan ? plan.like : null;
  }
  if (p.marker?.m === "heading") return headingLike(seq, index, p.marker.level);
  const tag = tagOf(p.meta);
  return plainLike(seq, index, tag, true) ?? plainLike(seq, index, tag, false);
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
 * its own run of item lines; else, for a bulleted line, the document's nearest bulleted item of that level, which
 * looks the same wherever it is; else the new list that the run's first line becoming an item starts, a line the
 * document has before a new one. `moved`: a new block, which copies its like in the save that deletes a moved block,
 * joins a moved item's own list too.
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

/** The entries of the document's tables, by nearness to `index`: those above it, then those below. */
const tablesFrom = (seq: readonly Entry[], index: number): Entry[] =>
  [...outward(seq.length, index, false)].flatMap((k) => {
    const e = seq[k];
    return e?.base?.block.kind === "table" && e.base.line.kind === "fixed" ? [e] : [];
  });

/**
 * The table whose look a new table at `index` takes: the nearest above, else below. One whose line names a table style
 * takes the nearest table that shows that style, first one that shows lines, or none, as the line says, and a header
 * row as it does, so a line copied from a table's own takes that table's look; null where no table shows the style.
 */
export function tableLike(
  seq: readonly Entry[],
  index: number,
  asked: Pick<NewBlock, "tableStyle" | "lined"> = {},
): AnchorId | null {
  const near = tablesFrom(seq, index);
  const { tableStyle: style, lined } = asked;
  if (style === undefined) return near[0]?.base?.anchor ?? null;
  const fit = (e: Entry): number => {
    const line = e.base?.line.kind === "fixed" ? e.base.line : null;
    const tag = line === null ? null : tableTag(line.raw);
    if (tag?.rest.includes(style) !== true) return -1;
    const bare = line?.meta?.includes(TABLE_LOOK.noLines) === true;
    return (bare === (lined?.lines === false) ? 2 : 0) + (tag.header === (lined?.header === true) ? 1 : 0);
  };
  const best = Math.max(-1, ...near.map(fit));
  return best < 0 ? null : (near.find((e) => fit(e) === best)?.base?.anchor ?? null);
}

/** The kinds a document's lines have, for no_model_block's sentence. */
export function kindsIn(seq: readonly Entry[]): string[] {
  const kinds = new Set<string>();
  for (const e of seq) {
    const b = e.base?.block;
    if (b === undefined || !("text" in b) || b.inCell !== null) continue;
    const tag = e.base?.line.kind === "block" ? tagOf(e.base.line.meta) : null;
    const kind =
      b.kind === "heading"
        ? `heading ${b.headingLevel ?? 1}`
        : b.kind === "list_item"
          ? `list item at level ${(b.list?.level ?? 0) + 1}`
          : "plain paragraph";
    kinds.add(tag === null ? kind : `${kind} [${tag}]`);
  }
  return [...kinds];
}
