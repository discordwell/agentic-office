// The style a paragraph takes as it becomes a list item, as Word's bullet and numbering buttons give it: List
// Paragraph for a Normal paragraph (itemStyle), the style of the items whose list it joins (joinStyle), or the look of
// the document's own lists of the new list's kind and form (newItemStyle).
import type { OwnList } from "@agentic-office/contracts";
import { findStyle, headingLevel, paragraphStyleName, type StyleSheet } from "../styles/index.ts";
import type { Definition } from "../styles/define.ts";
import { builtinShown, builtinStyle, builtinXml } from "../styles/builtins.ts";
import { formAt, kindAt, type ListKind } from "../styles/lists.ts";
import type { WPara } from "../wml/index.ts";
import type { Context, Target } from "./targets.ts";

export interface ItemStyle {
  readonly id: string;
  readonly shown: string;
  readonly define?: Definition;
  /** List Paragraph, which our items carry contextual spacing beside. */
  readonly listParagraph?: true;
}

/**
 * The style a Normal paragraph takes as it becomes a list item, as Word's bullet and numbering buttons give it: List
 * Paragraph, with its definition when the document lacks it, and contextual spacing on the item itself, since a
 * document's own List Paragraph may lack it, and without it each item keeps Normal's space after. Another style
 * stays.
 */
export function itemStyle(sheet: StyleSheet, p: WPara): ItemStyle | null {
  if ((p.styleId ?? sheet.defaultParagraph) !== sheet.defaultParagraph) return null;
  const found = findStyle(sheet, "List Paragraph", "paragraph");
  if (found.ok)
    return {
      id: found.style.id,
      shown: paragraphStyleName(sheet, found.style.id),
      listParagraph: true,
    };
  const built = builtinStyle(sheet, "List Paragraph", "paragraph");
  if (built === null) return null;
  const define: Definition = { k: "style", id: built.id, xml: builtinXml(sheet, built) };
  return { id: built.id, shown: builtinShown(sheet, built), define, listParagraph: true };
}

/**
 * The style a Normal paragraph takes as it joins the list of an item of style `like`: that item's, so it looks like
 * the items it joins, unless that is the default or a heading's. Another style stays.
 */
export function joinStyle(sheet: StyleSheet, p: WPara, like: string | null): ItemStyle | null {
  const plain = sheet.defaultParagraph;
  if ((p.styleId ?? plain) !== plain || like === null || like === plain) return null;
  if (headingLevel(sheet, like, null) !== null) return null;
  return { id: like, shown: paragraphStyleName(sheet, like) };
}

/**
 * The style most of the story's list items of `kind` have (any kind for null), with `form` only those numbered in that
 * form (lists.ts formAt), by id; undefined with none.
 */
function itemsStyle(
  c: Context,
  t: Target,
  kind: ListKind | null,
  form?: string,
): string | undefined {
  const { sheet, numbering } = c.wdoc;
  const count = new Map<string, number>();
  for (const b of t.story.story.blocks) {
    const list = b.body.k === "text" ? b.body.list : null;
    if (list === null || b.source.k !== "p") continue;
    if (kind !== null && kindAt(numbering, sheet, list.listId, list.level) !== kind) continue;
    if (form !== undefined && formAt(numbering, sheet, list.listId, list.level) !== form) continue;
    const id = b.source.para.styleId ?? sheet.defaultParagraph ?? "";
    count.set(id, (count.get(id) ?? 0) + 1);
  }
  let best: [string, number] | undefined;
  for (const e of count) if (best === undefined || e[1] > best[1]) best = e;
  return best?.[0];
}

/**
 * The style a Normal paragraph takes as it starts a new list: the look of the document's own lists of its kind, those
 * numbered in its `form` first (a list typed 1. looks as the document's 1. list, not as its R1 list), so the items it
 * has keep theirs (no style where theirs have none); with none of its kind, that of the items of `like`, the list of
 * the file the document was made like (list-beside.ts likeList), else the list style the file defines for it (List
 * Bullet, List Number); else none where the document's other items have none; else Word's
 * (itemStyle). Another style stays.
 */
export function newItemStyle(
  c: Context,
  t: Target,
  p: WPara,
  kind: ListKind,
  form?: string,
  like: OwnList | null = null,
): ItemStyle | null {
  const sheet = c.wdoc.sheet;
  const plain = sheet.defaultParagraph ?? "";
  if ((p.styleId ?? plain) !== plain) return null;
  const own =
    (form === undefined ? undefined : itemsStyle(c, t, kind, form)) ??
    itemsStyle(c, t, kind) ??
    (like === null ? undefined : (like.style ?? plain));
  const word = itemStyle(sheet, p);
  if (own === undefined) {
    const listed = findStyle(sheet, kind === "bullet" ? "List Bullet" : "List Number", "paragraph");
    if (listed.ok)
      return { id: listed.style.id, shown: paragraphStyleName(sheet, listed.style.id) };
    return itemsStyle(c, t, null) === plain ? null : word;
  }
  if (own === plain) return null;
  return own === word?.id ? word : { id: own, shown: paragraphStyleName(sheet, own) };
}
