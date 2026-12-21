// A table cell's items made items of a list of the other kind, as a body line's are (relist.ts): a number typed on a
// bulleted paragraph the cell has, after "- " or in its place, or the bullet • or * on a numbered one; the shown ⟨1.⟩ or
// ⟨•⟩ typed as the other; and a cell's numbers all left out. A number or bullet typed in place of the item's own kind
// goes, as the document marks the item.
import { tokensMatchText } from "@agentic-office/contracts/marks";
import type { CellForm } from "@agentic-office/contracts/folder";
import type { Written } from "./cell-numbers.ts";
import { kindOfLabel, withoutTypedLabel, type ListKind } from "./lists.ts";

/** A paragraph the cell has read as an item of the list its line asks for. */
export interface TurnedPart extends Written {
  /** The number typed on it, which a numbered list it starts is numbered from; null for a bullet. */
  readonly typed: string | null;
  /** The kind of the list it leaves its own for; null where it stays in its own. */
  readonly turned: ListKind | null;
}

const MARK = /^(?:[0-9]{1,3}[.)]|[•*])$/u;
const itemOf = (f: CellForm | null | undefined) =>
  f?.marker?.m === "item" ? { marker: f.marker, label: f.label ?? null } : null;
const wordsOf = (w: Written): string => tokensMatchText(w.tokens).trim();

/** The number or bullet typed at the start of a part's words, and the words after it; null for none. */
function typedMark(w: Written): { readonly label: string; readonly tokens: Written["tokens"] } | null {
  const [first, ...rest] = w.tokens;
  if (first?.t !== "text") return null;
  if (first.text.startsWith("* "))
    return { label: "*", tokens: [{ ...first, text: first.text.slice(2) }, ...rest] };
  const typed = withoutTypedLabel(w.tokens);
  return typed === null || !MARK.test(typed.label) ? null : { label: typed.label, tokens: typed.text };
}

/** One of the cell's items as its line writes it now; null where it writes no other mark on it than the shown one. */
function readPart(was: Written, now: Written): TurnedPart | null {
  const [had, item] = [itemOf(was.form), itemOf(now.form)];
  const own = kindOfLabel(had?.label ?? null);
  if (had === null || own === null) return null;
  if (item === null && (now.form?.marker !== undefined || now.form?.tag !== undefined)) return null;
  const form: CellForm = { ...(now.form ?? {}), marker: item?.marker ?? had.marker };
  const shown = item?.label ?? null;
  const typed = shown === null ? typedMark(now) : null;
  if (typed !== null && wordsOf(was).startsWith(typed.label)) return null;
  const label = shown ?? typed?.label ?? null;
  if (label === null) return null;
  const kind = label === "*" ? "bullet" : kindOfLabel(label);
  if (typed === null && kind === own) return null;
  const { label: _, ...bare } = form;
  return {
    form: bare,
    tokens: typed?.tokens ?? now.tokens,
    typed: kind === "number" && kind !== own ? label : null,
    turned: kind === own ? null : kind,
  };
}

/** Whether a numbered item's part is written "- " with its number left out. */
const leftOut = (was: Written, now: Written): boolean => {
  const item = itemOf(now.form);
  return (
    kindOfLabel(itemOf(was.form)?.label ?? null) === "number" &&
    item !== null &&
    item.label === null &&
    typedMark(now) === null
  );
};

/**
 * A cell's parts read so, `had` giving each part's paragraph as the document has it, null for a new one; and whether a
 * number was left out of one with nothing else said, which keeps it. `moved`: the cell's own paragraphs are in another
 * order, which numbers left out go with.
 */
export function turnedParts(
  parts: readonly Written[],
  had: readonly (Written | null)[],
  moved: boolean,
): { readonly parts: readonly (TurnedPart | null)[]; readonly kept: boolean } {
  const read = parts.map((now, n) => {
    const was = had[n] ?? null;
    return was === null ? null : readPart(was, now);
  });
  const numbered = parts.flatMap((now, n) => {
    const was = had[n] ?? null;
    if (was === null || kindOfLabel(itemOf(was.form)?.label ?? null) !== "number") return [];
    return [{ n, now, left: leftOut(was, now), same: wordsOf(was) === wordsOf(now) }];
  });
  const left = numbered.filter((x) => x.left);
  const others = numbered.filter((x) => !x.left);
  const bullets =
    left.length > 0 &&
    !moved &&
    others.every((x) => read[x.n]?.turned === "bullet") &&
    (others.length > 0 || left.some((x) => x.same));
  if (!bullets) return { parts: read, kept: left.some((x) => x.same) };
  for (const x of left) read[x.n] = { ...x.now, typed: null, turned: "bullet" };
  return { parts: read, kept: false };
}
