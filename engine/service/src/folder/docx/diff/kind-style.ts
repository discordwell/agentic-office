// The style a new list in a cell takes from the document's own lists.
import { clauseStyles, type StyledItem } from "../../../core/styles/lists.ts";
import type { BaseView } from "./base.ts";
import { kindOfLabel, sameForm, type ListKind } from "./lists.ts";

/** Each block with words, an item its style alone numbers with whether a list typed `typed` numbers as it does. */
const styledItems = (view: BaseView, typed: string): (StyledItem | null)[] =>
  [...view.base.blocks.values()].flatMap(({ block }) => {
    if (block.kind === "list_item" && view.base.styleListed?.has(block.anchor) === true)
      return [{ style: block.style, same: sameForm(typed, block.list?.label ?? null) }];
    return "text" in block && block.text.trim() === "" ? [] : [null];
  });

/**
 * The style most of the document's items of a kind have, what a new list of that kind looks like: none of a style that
 * numbers the document's clauses (clauseStyles). `typed`: the new list's first number.
 */
export function kindStyle(view: BaseView, kind: ListKind, typed: string): string | undefined {
  const clauses = kind === "number" ? clauseStyles(styledItems(view, typed)) : new Set<string>();
  const count = new Map<string, number>();
  for (const { block } of view.base.blocks.values())
    if (
      block.kind === "list_item" &&
      kindOfLabel(block.list?.label ?? null) === kind &&
      !clauses.has(block.style)
    )
      count.set(block.style, (count.get(block.style) ?? 0) + 1);
  return [...count].sort((a, b) => b[1] - a[1])[0]?.[0];
}
