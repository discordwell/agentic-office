// The numbers typed before the words of a table cell's paragraphs, "1. … ¶ 2. … ¶ 3. …". Each is a numbered item, as on
// a body line (lists.ts), one the cell had as well as a new one, so a cell never holds typed numbers beside a list of
// the rest; but a number alone in its cell, on a paragraph the cell had, is the cell's words. Where the document
// numbers a cell's paragraphs by hand, as typed words, each number typed there is words too, and so is one in a moved
// row, or on a paragraph moved into a cell, that the document types.
import type { InlineToken } from "@agentic-office/contracts";
import type { CellForm } from "@agentic-office/contracts/folder";
import type { AnchorId } from "@agentic-office/types";
import type { BaseView } from "./base.ts";
import { goesOn, itemLevel, type ItemRun } from "./cell-form.ts";
import { headingTagged, kindOfLabel, withoutTypedLabel } from "./lists.ts";
import type { Entry } from "./seq.ts";

/** "1. " at the start of a cell paragraph's words. */
const NUMBER = /^[0-9]{1,3}[.)] /u;

/** A paragraph of a cell as its line writes it. */
export interface Written {
  readonly tokens: readonly InlineToken[];
  readonly form: CellForm | null;
}

/** One read with its typed number: where that numbers it, an item's form and the words after the number. */
export interface NumberedPart extends Written {
  /** The number typed before its words, which it is a numbered item by; null for none, or one that is words. */
  readonly typed: string | null;
}

/**
 * "1. " before a plain paragraph's words: a numbered item, the number taken off, as on a body line (lists.ts), where a
 * paragraph tagged with a heading style keeps it.
 */
export function typedOf(
  tokens: readonly InlineToken[],
  form: CellForm | null,
): {
  readonly typed: string | null;
  readonly tokens: readonly InlineToken[];
} {
  const first = tokens[0];
  if (form?.marker !== undefined || headingTagged({ meta: form?.tag === undefined ? [] : [form.tag] }))
    return { typed: null, tokens };
  if (first?.t !== "text" || !NUMBER.test(first.text)) return { typed: null, tokens };
  const t = withoutTypedLabel(tokens);
  return t === null ? { typed: null, tokens } : { typed: t.label, tokens: t.text };
}

/** Whether the document numbers one of these paragraphs by hand: a plain one whose words start with a number. */
export const byHand = (view: BaseView, anchors: readonly (AnchorId | null)[]): boolean =>
  anchors.some((a) => {
    const b = a === null ? undefined : view.base.blocks.get(a)?.block;
    return b?.kind === "paragraph" && NUMBER.test(b.text);
  });

/** Whether a new row line's cells hold paragraphs numbered by hand: its own, where it is moved, or ones moved there. */
export function rowByHand(view: BaseView, e: Entry): boolean {
  const { anchor } = e.line;
  const ids = e.line.kind === "row" ? (e.line.ids ?? []) : [];
  const own = [...(e.base?.cells ?? []), ...(e.from?.cells ?? [])];
  return byHand(view, [anchor === "new" ? null : anchor, ...ids.flat(), ...own.flat()]);
}

/**
 * A cell's paragraphs read with their typed numbers. `had`: whether each is one the document has; `hand`: whether it
 * numbers one of them by hand.
 */
export function numberedParts(
  parts: readonly Written[],
  had: readonly boolean[],
  hand: boolean,
): NumberedPart[] {
  const read = parts.map(({ tokens, form }) => ({ form, ...typedOf(tokens, form) }));
  const numbers = read.filter(
    (p) => p.typed !== null || kindOfLabel(p.form?.label ?? null) === "number",
  ).length;
  return read.map((p, n): NumberedPart => {
    if (p.typed === null || hand || (numbers === 1 && had[n] === true))
      return { tokens: parts[n]?.tokens ?? [], form: p.form, typed: null };
    return { ...p, form: { ...(p.form ?? {}), marker: { m: "item", level: 1 } } };
  });
}

/**
 * The run each new item above a paragraph the save makes an item stands in, that one the last of it, by place: the
 * list starts at that one, which each names by its anchor, where a new one could name only its own insert's blocks.
 * `becomes`: the anchor of each paragraph the save makes an item; `fresh`: whether each is a new one.
 */
export function itemRuns(
  parts: readonly NumberedPart[],
  becomes: readonly (AnchorId | null)[],
  fresh: readonly boolean[],
): (ItemRun | null)[] {
  const runs: (ItemRun | null)[] = parts.map(() => null);
  const label = (n: number): string | null => parts[n]?.typed ?? parts[n]?.form?.label ?? null;
  let from = 0;
  parts.forEach(({ form }, n) => {
    const above = { form: parts[n - 1]?.form ?? null, number: label(n - 1) };
    if (!goesOn(above, itemLevel(form), label(n))) from = n;
    if (fresh[n] === true) return;
    const starter = becomes[n] ?? null;
    if (starter !== null) runs.fill({ starter, label: label(from) }, from, n + 1);
    from = n + 1;
  });
  return runs;
}

/** An item's words with its typed number before them again, as its line writes it. */
export function withNumber(
  typed: string | null,
  tokens: readonly InlineToken[],
): readonly InlineToken[] {
  if (typed === null) return tokens;
  const [first, ...rest] = tokens;
  return first?.t === "text" && first.marks.length === 0 && first.look === undefined
    ? [{ ...first, text: `${typed} ${first.text}` }, ...rest]
    : [{ t: "text", text: `${typed} `, marks: [] }, ...tokens];
}
