// Which block a new line copies (`like` by kind): an item an item of the list it joins (list-plan.ts); a heading the
// nearest heading of its level; an equation alone on its line the nearest such line, whole; a plain line the nearest
// plain block above with the same tag, else below. A new table copies the nearest table above, else below, or the
// nearest that shows the style its line names; a new row's model is row-model.ts's.
import type { InlineToken } from "@agentic-office/contracts";
import { isEquation } from "@agentic-office/contracts/marks";
import type { AnchorId, NewBlock } from "@agentic-office/types";
import { FACTS, tagOf } from "./block.ts";
import { LIKE } from "./faces.ts";
import type { BlockParts } from "./line.ts";
import { listPlan, outward } from "./list-plan.ts";
import { sameNumberForm } from "./number-form.ts";
import type { Entry } from "./seq.ts";
import { tableTag } from "./table-tag.ts";
import { TABLE_LOOK } from "../parse/table-words.ts";

/**
 * The nearest heading of the line's level, of those whose number has the form of the one typed on the line where any
 * has (`label`), so "# Appendix B" beside the last section still copies ⟨Appendix A⟩. With no number typed, one that
 * a list numbers above it comes before one of another list below it: a section put in last is no appendix.
 */
function headingLike(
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
  if (p.marker?.m === "heading") return headingLike(seq, index, p.marker.level, p.label);
  const tag = tagOf(p.meta);
  return plainLike(seq, index, tag, true) ?? plainLike(seq, index, tag, false);
}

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
