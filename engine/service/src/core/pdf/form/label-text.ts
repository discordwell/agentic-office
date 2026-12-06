// A label's text as a person reads it: its words, its shape, the clause of a long line that asks for a check, the
// name a partial name gives in words, and whether the field's tooltip agrees with it; and the one label matcher,
// which serves pdf_find's label query and a fill by label, so the two never disagree.
import type { FieldLabel } from "@agentic-office/contracts";
import { foldLookalikes } from "@agentic-office/contracts/fold";
import type { AnchorId } from "@agentic-office/types";
import { ITEM, ITEM_ONLY, OPTION } from "./place-lines.ts";

/** The words of a text: split at blanks and punctuation, look-alikes folded, without case. */
export function wordsOf(text: string): string[] {
  return foldLookalikes(text)
    .folded.toLowerCase()
    .split(/[^\p{L}\p{N}]+/u)
    .filter((w) => w !== "");
}

export const LONG_WORDS = 16;
export const THEN_WORDS = 6;
/** A step a form asks for, not a thing it names: a long line cut down to one is running text. */
export const INSTRUCTION: RegExp =
  /^(?:Enter|Add|Subtract|Multiply|Divide|Combine|Check|If|See|Complete|Attach|Include|Use)\b/u;
/** A line that asks for a box's check. */
export const CHECK: RegExp = /\bcheck (?:here|this box|the box)\b/iu;

/** Text that names nothing by itself: an item ("iii", "2c"), or a value ("7%", "709", ", 20", "× 0.124 ="). */
export const itemOnly = (text: string): boolean =>
  (text.match(/\p{L}/gu)?.length ?? 0) < 2 || ITEM_ONLY.test(text.trim());

/** A label as a person reads it: blanks folded, a line number repeated at its end dropped, a long one cut. */
export function shapeLabel(text: string): string {
  let t = text.replace(/\s+/gu, " ").trim();
  const words = t.split(" ");
  const first = words[0] ?? "";
  if (words.length > 2 && /^\d+[a-z]?$/u.test(first) && words.at(-1) === first)
    t = words.slice(0, -1).join(" ");
  return t.split(" ").length <= LONG_WORDS ? t : cutLong(t);
}

/** A long label loses its long asides in parentheses, then keeps its first sentence, else its first clause. */
function cutLong(text: string): string {
  let t = text;
  const bare = t.replace(/\s*\((?:[^()\s]*\s){6,}[^()]*\)/gu, "").trim();
  if (bare.split(" ").length >= 2) t = bare;
  const sentence = /^(.+?[.!?])\s+(?=[A-Z(])/u.exec(t)?.[1];
  // A return's line names its result in a later sentence ("This is your total income"), which the cut keeps.
  const named = /(?<=[.!?]\s)This is (?:your|the) [^.!?]+/u.exec(t)?.[0];
  if (sentence !== undefined && named !== undefined) return `${sentence} ${named}`;
  if (sentence !== undefined && sentence.split(" ").length >= 2) t = sentence;
  // A sentence cut inside a long aside loses the aside: "identity theft (example: input 2024 for... in 2025.".
  const open = t.replace(/\s*\((?:[^()\s]*\s){6,}[^()]*$/u, "").trim();
  if (open.split(" ").length >= 2) t = open;
  if (t.split(" ").length <= LONG_WORDS) return t;
  // "If X, then enter Y" names Y when Y names a thing ("enter the total taxable annual pay from all jobs"), not a
  // step ("enter the amount here"); the item number stays in front.
  const item = ITEM.exec(t)?.[0] ?? "";
  const then = /^If\s[^,]+,\s(?:then\s)?([^,]+)/u.exec(t.slice(item.length))?.[1];
  if (then !== undefined && then.split(" ").length >= THEN_WORDS) return `${item}${then}`;
  const clause = /^(.+?),\s/u.exec(t)?.[1];
  return clause !== undefined && clause.split(" ").length >= 2 ? clause : t;
}

/**
 * A box's long line names the box by the sentence that asks for its check, with the line's item: "If you do not want
 * to claim the ACTC, check here", or, when that sentence is long and goes on to what the check means, from the check
 * on: "3b check this box if you have any foreign partners". "If you check this box, skip line 5" asks nothing.
 */
export function checkClause(text: string): string {
  const t = text.replace(/\s+/gu, " ").trim();
  if (t.split(" ").length <= LONG_WORDS) return text;
  const item = ITEM.exec(t)?.[0] ?? "";
  const asks = t
    .slice(item.length)
    .split(/(?<=[.!?])\s+(?=[A-Z(])/u)
    .filter((s) => CHECK.test(s) && !/\bif you check\b/iu.test(s))
    .at(-1);
  if (asks === undefined) return text;
  const from = asks.slice(asks.search(CHECK));
  const means = /^check \S+(?: box)? (?:if|and continue) /iu.test(from);
  const clause = asks.split(" ").length > LONG_WORDS && means ? from : asks;
  return `${item}${clause.replace(/[\s.]+$/u, "")}`;
}

/**
 * A long text over a box that runs on into it, its last sentence unended, is named by that sentence, which the box
 * completes: "... you may mark them as N/A. Return to us in the envelope provided or fax the form to".
 */
export function intoBox(text: string): string {
  const t = text.replace(/\s+/gu, " ").trim();
  if (t.split(" ").length <= LONG_WORDS || /[.:?!)]$/u.test(t)) return text;
  const last = t.split(/(?<=[.!?])\s+(?=\p{Lu})/u).at(-1) ?? t;
  return last !== t && last.split(" ").length >= 2 ? last : text;
}

/**
 * The option a long run after a button opens with: "Yes." of "Yes. Complete line 6f. If more than one, list on a
 * sheet". A short one ("Yes. Go to line 4.") is the option's words whole.
 */
export function optionOpening(text: string): string | null {
  const t = text.replace(/\s+/gu, " ").trim();
  if (t.split(" ").length <= LONG_WORDS) return null;
  const head = /^(\S+?[.:])\s+\p{Lu}/u.exec(t)?.[1];
  return head !== undefined && OPTION.test(head) ? head : null;
}

/** A label's item, "1.a." of "1.a. Family Name" or "7a" of "7a Wages", or a grid's counted row, "row 3 · ". */
const LABEL_ITEM = /^(?:row (\d{1,3}) ·|\(?(\d{1,2})([a-z])?(?:[.)]\s?\(?([a-z])[.)])?[.)]?)\s/iu;
/** A tooltip's item ("1. A.", "7b."), unless it is a part, a page, a form or another item it refers to. */
const TIP_ITEM = /(?<![\p{L}\p{N}])(\d{1,2})([a-z])?\.(?:\s?([a-z])\.)?/giu;
const REFERS =
  /(?:\b(?:parts?|sections?|pages?|schedules?|forms?|items?|numbers|lines?|questions?|through|and|or|to)|[-–])\s*$/iu;
const NUMBERS =
  "one two three four five six seven eight nine ten eleven twelve thirteen fourteen fifteen".split(
    " ",
  );
const ORDINALS =
  "first second third fourth fifth sixth seventh eighth ninth tenth eleventh twelfth thirteenth fourteenth fifteenth".split(
    " ",
  );
const TIP_ROW = new RegExp(`\\b(?:row|line)\\s+(\\d{1,3}|${NUMBERS.join("|")})\\b`, "giu");
const TIP_ORDINAL = new RegExp(`\\b(?:${ORDINALS.join("|")})\\b`, "giu");
const ASIDE = /\([^()]*(?:\)|$)/gu;

const rowOf = (word: string): string => {
  const w = word.toLowerCase();
  const at = NUMBERS.indexOf(w) + 1 || ORDINALS.indexOf(w) + 1;
  return at > 0 ? String(at) : w;
};

/**
 * The tooltip's text that must hold the label's other words, "differs" when the tooltip names another item or row, or
 * null when it names neither the label's item nor its row. A label without an item is held to what follows the
 * tooltip's last item, which names the field more closely than the parts and sections before it.
 */
function tooltipFrom(
  item: RegExpExecArray | null,
  tooltip: string,
): { readonly text: string } | "differs" | null {
  const items = [...tooltip.matchAll(TIP_ITEM)].filter(
    (m) => !REFERS.test(tooltip.slice(0, m.index)),
  );
  const row = item?.[1];
  if (row !== undefined) {
    const rows = [...tooltip.matchAll(TIP_ROW)].map((m) => rowOf(m[1] ?? ""));
    if (rows.length > 0 && !rows.includes(row)) return "differs";
    const ordinals = [...tooltip.matchAll(TIP_ORDINAL)].map((m) => rowOf(m[0]));
    return rows.includes(row) || ordinals.includes(row) ? { text: tooltip } : null;
  }
  if (item === null) {
    const last = items.at(-1);
    return { text: last === undefined ? tooltip : tooltip.slice(last.index + last[0].length) };
  }
  if (items.length === 0) return null;
  const letter = (item[3] ?? item[4])?.toLowerCase();
  const hit = items.find((m) => {
    const l = (m[2] ?? m[3])?.toLowerCase();
    return m[1] === item[2] && (letter === undefined || l === undefined || l === letter);
  });
  return hit === undefined ? "differs" : { text: tooltip.slice(hit.index) };
}

/**
 * Whether a field's tooltip agrees with its printed label on the words that identify the field: the label's item
 * among the tooltip's own ("1. A." for "1.a.", not "Part 1" or "Item Number 1."), or a grid's counted row in the
 * tooltip's ("Row 3", "Line three", "third"), and every other word of the label, asides in parentheses left out.
 */
export function tooltipSays(label: string, tooltip: string | null): "agrees" | "differs" | null {
  if (tooltip === null) return null;
  const item = LABEL_ITEM.exec(label);
  const from = tooltipFrom(item, tooltip);
  if (from === null || from === "differs") return from;
  const name = wordsOf(label.slice(item?.[0].length ?? 0).replace(ASIDE, " "));
  const have = new Set(wordsOf(from.text));
  return name.length > 0 && name.every((w) => have.has(w)) ? "agrees" : null;
}

/** "OwnerName[0]" to "Owner name": camel case, digits and underscores split into words. */
export function nameWords(partial: string): string {
  const bare = partial.replace(/\[\d+\]$/u, "");
  const spaced = bare
    .replace(/([a-z])([A-Z])/gu, "$1 $2")
    .replace(/([A-Za-z])(\d)/gu, "$1 $2")
    .replace(/[_\-.]+/gu, " ")
    .trim()
    .toLowerCase();
  return spaced.charAt(0).toUpperCase() + spaced.slice(1);
}

/** The fields a label query names: every word of it among a field's label words, or its section's and label's. */
export function matchLabel(
  query: string,
  fields: readonly {
    readonly anchor: AnchorId;
    readonly label: FieldLabel;
    readonly section: string | null;
    readonly tooltip: string | null;
  }[],
): AnchorId[] {
  const want = wordsOf(query);
  if (want.length === 0) return [];
  const all = (words: readonly string[]): boolean => {
    const have = new Set(words);
    return want.every((w) => have.has(w));
  };
  const byLabel = fields.filter((f) => {
    const label = wordsOf(f.label.text ?? "");
    return all(label) || all([...wordsOf(f.section ?? ""), ...label]);
  });
  if (byLabel.length > 0) return byLabel.map((f) => f.anchor);
  return fields.filter((f) => all(wordsOf(f.tooltip ?? ""))).map((f) => f.anchor);
}
