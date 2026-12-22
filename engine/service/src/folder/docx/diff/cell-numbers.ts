// The numbers typed before the words of a table cell's paragraphs, "1. … ¶ 2. … ¶ 3. …". Each is a numbered item, as on
// a body line (lists.ts), one the cell had as well as a new one, so a cell never holds typed numbers beside a list of
// the rest; but a number alone in its cell, as in "2. Deliveries", is the cell's words, save in a new row under a cell
// that ends with an item of a numbered list. Where the document numbers a cell's paragraphs by hand, as typed words,
// each number typed there is words too, and so is one in a moved row, or on a paragraph moved into a cell, that the
// document types.
import type { InlineToken } from "@agentic-office/contracts";
import type { CellForm } from "@agentic-office/contracts/folder";
import type { AnchorId } from "@agentic-office/types";
import type { BaseView } from "./base.ts";
import { goesOn, itemLevel, type ItemRun } from "./cell-form.ts";
import { headingTagged, kindOfLabel, LETTER_DOT, withoutTypedLabel } from "./lists.ts";
import type { Entry } from "./seq.ts";

/** "1. " at the start of a cell paragraph's words. */
const NUMBER = /^[0-9]{1,3}[.)] /u;

/** A paragraph of a cell as its line writes it. */
export interface Written {
  readonly tokens: readonly InlineToken[];
  readonly form: CellForm | null;
  /** The document has it as a list's item, whose words may start with a number (cell-turned.ts reads one typed there). */
  readonly item?: boolean;
}

/** One read with its typed number: where that numbers it, an item's form and the words after the number. */
export interface NumberedPart extends Written {
  /** The number typed before its words, which it is a numbered item by; null for none, or one that is words. */
  readonly typed: string | null;
}

/** Whether a new paragraph is written as an item with no ⟨label⟩, "- 1. words", where a number is the item's own. */
const bareItem = ({ form, item }: Written): boolean =>
  form?.marker?.m === "item" && form.label === undefined && item !== true;

/**
 * "1. " before a plain paragraph's words: a numbered item, the number taken off, as on a body line (lists.ts), where a
 * paragraph tagged with a heading style keeps it; and "1. " or "a) " after the "- " of one written as an item.
 */
function typedOf(part: Written): Pick<NumberedPart, "typed" | "tokens"> {
  const { tokens, form } = part;
  const none = { typed: null, tokens };
  const tagged = headingTagged({ meta: form?.tag === undefined ? [] : [form.tag] });
  const t = tagged ? null : withoutTypedLabel(tokens);
  if (t?.kind !== "number") return none;
  const number = bareItem(part)
    ? !LETTER_DOT.test(t.label)
    : form?.marker === undefined && NUMBER.test(`${t.label} `);
  return number ? { typed: t.label, tokens: t.text } : none;
}

/** Whether a new row's cell ends with a numbered item, or with a number typed that goes on from one above it. */
const endsNumbered = (cell: readonly (readonly InlineToken[])[], forms: readonly (CellForm | null)[]): boolean => {
  const form = forms[cell.length - 1] ?? null;
  const part = { tokens: cell.at(-1) ?? [], form };
  return typedOf(part).typed !== null || kindOfLabel(form?.label ?? null) === "number";
};

/**
 * Whether the cells above a new row's, each nearest first in `rows`, end with a numbered item: the document's, or new
 * rows' that go on from it. `label`: the label of the paragraph that ends a cell of a row the document has.
 */
export function underItems(
  rows: readonly Entry[],
  label: (e: Entry, k: number) => string | null,
): (k: number) => boolean {
  return (k) => {
    for (const e of rows) {
      if (e.base !== null) return kindOfLabel(label(e, k)) === "number";
      if (e.line.kind !== "row" || !endsNumbered(e.line.cells[k] ?? [], e.line.forms?.[k] ?? []))
        return false;
    }
    return false;
  };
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

/** How many of a cell's paragraphs are numbered: by a number typed before their words, or as items by their label. */
const numbersIn = (parts: readonly { typed: string | null; form: CellForm | null }[]): number =>
  parts.filter((p) => p.typed !== null || kindOfLabel(p.form?.label ?? null) === "number").length;

/**
 * A cell's paragraphs read with their typed numbers. `hand`: whether the document numbers one of them by hand; `under`:
 * whether the cell above a new row's ends with a numbered item, whose list a number alone in its cell goes on from.
 */
export function numberedParts(
  parts: readonly Written[],
  hand: boolean,
  under = false,
): NumberedPart[] {
  const read = parts.map((part) => ({ form: part.form, ...typedOf(part) }));
  const words = hand || numbersIn(read) < (under ? 1 : 2);
  return read.map((p, n): NumberedPart => {
    const marker = p.form?.marker;
    if (p.typed === null || (words && marker === undefined))
      return { tokens: parts[n]?.tokens ?? [], form: p.form, typed: null };
    return { ...p, form: { ...(p.form ?? {}), marker: marker ?? { m: "item", level: 1 } } };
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
