// The style a paragraph takes as it becomes a list item, as Word's bullet and numbering buttons give it: List
// Paragraph for a Normal paragraph (itemStyle), the style of the items whose list it joins (joinStyle), or the look of
// the document's own lists of the new list's kind and form (newItemStyle).
import type { OwnList } from "@agentic-office/contracts";
import {
  findStyle,
  headingLevel,
  paragraphStyleName,
  styleNumbering,
  type StyleSheet,
} from "../styles/index.ts";
import type { Definition } from "../styles/define.ts";
import { builtinShown, builtinStyle, builtinXml } from "../styles/builtins.ts";
import { clauseStyles, formAt, kindAt, type ListKind, type StyledItem } from "../styles/lists.ts";
import type { WPara } from "../wml/index.ts";
import type { Context, Target } from "./targets.ts";

export interface ItemStyle {
  readonly id: string;
  readonly shown: string;
  readonly define?: Definition;
  /** List Paragraph, which our items carry contextual spacing beside. */
  readonly listParagraph?: true;
}

/** List Paragraph as a new item takes it, with its definition when the document lacks it. */
function listParagraph(sheet: StyleSheet): ItemStyle | null {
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

/** Whether a style numbers its paragraphs itself, as List Bullet does. */
const numbersItself = (sheet: StyleSheet, id: string): boolean =>
  (styleNumbering(sheet, id)?.numId ?? null) !== null;

/** Whether a style is a list's of one kind, as List Bullet is: one that numbers itself, and no heading's. */
const ofOneKind = (sheet: StyleSheet, id: string): boolean =>
  headingLevel(sheet, id, null) === null && numbersItself(sheet, id);

/** Whether a paragraph is an item of a list of the other kind than `kind`, which it leaves for one of `kind`. */
export function turnedFrom(c: Context, t: Target, kind: ListKind | null): boolean {
  const list = t.block.body.k === "text" ? t.block.body.list : null;
  if (list === null || kind === null) return false;
  const now = kindAt(c.wdoc.numbering, c.wdoc.sheet, list.listId, list.level);
  return now !== null && now !== kind;
}

/** What makes a paragraph's own style give way to its new list's. */
export interface Joins {
  /** A new line, whose style is only that of the line it copied (SetList.fresh). */
  readonly fresh: boolean;
  /** An item of a list of the other kind (turnedFrom). */
  readonly turned: boolean;
}

/**
 * Whether a style gives way to a list's: any on a `fresh` line; of a `turned` item only one of the other kind's lists,
 * as List Bullet, since its line shows its style and asks for no other; else the default one.
 */
const givesWay = (sheet: StyleSheet, id: string | null, how: Joins): boolean =>
  how.fresh || (how.turned ? id !== null && ofOneKind(sheet, id) : id === sheet.defaultParagraph);

/**
 * The style a Normal paragraph takes as it becomes a list item, as Word's bullet and numbering buttons give it: List
 * Paragraph, with its definition when the document lacks it, and contextual spacing on the item itself, since a
 * document's own List Paragraph may lack it, and without it each item keeps Normal's space after. Another style
 * stays.
 */
export function itemStyle(sheet: StyleSheet, p: WPara): ItemStyle | null {
  return (p.styleId ?? sheet.defaultParagraph) === sheet.defaultParagraph
    ? listParagraph(sheet)
    : null;
}

/**
 * The style a paragraph takes as it joins the list of an item of style `like`: that item's, so it looks like the items
 * it joins, unless that is a heading's, or the default on a line that is not `fresh`. A style that does not give way
 * (givesWay) stays.
 */
export function joinStyle(
  sheet: StyleSheet,
  p: WPara,
  like: string | null,
  how: Joins,
): ItemStyle | null {
  const plain = sheet.defaultParagraph;
  const [id, to] = [p.styleId ?? plain, like ?? plain];
  if (to === null || to === id || !givesWay(sheet, id, how)) return null;
  if ((to === plain && !how.fresh) || headingLevel(sheet, to, null) !== null) return null;
  return { id: to, shown: paragraphStyleName(sheet, to) };
}

/** The names of the styles that number the clauses of a paragraph's story, and look as no list numbered in `form`. */
function clausesOf(c: Context, t: Target, form: string | undefined): ReadonlySet<string> {
  const { sheet, numbering } = c.wdoc;
  return clauseStyles(
    t.story.story.blocks.flatMap((b): (StyledItem | null)[] => {
      if (b.source.k !== "p" || b.body.k !== "text") return [null];
      const list = b.body.list;
      if (list !== null && (b.source.para.numPr?.numId ?? null) === null) {
        const same = form === undefined || formAt(numbering, sheet, list.listId, list.level) === form;
        return [{ style: paragraphStyleName(sheet, b.source.para.styleId), same }];
      }
      return b.body.text.trim() === "" ? [] : [null];
    }),
  );
}

/**
 * The style most of the story's list items of `kind` have (any kind for null), with `form` only those numbered in that
 * form (lists.ts formAt), by id; undefined with none. A numbered heading is no item, nor one of `clauses`.
 */
function itemsStyle(
  c: Context,
  t: Target,
  kind: ListKind | null,
  clauses: ReadonlySet<string>,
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
    if (headingLevel(sheet, id, null) !== null || clauses.has(paragraphStyleName(sheet, id))) continue;
    count.set(id, (count.get(id) ?? 0) + 1);
  }
  let best: [string, number] | undefined;
  for (const e of count) if (best === undefined || e[1] > best[1]) best = e;
  return best?.[0];
}

/** Whether a paragraph with words of the story, outside its lists, has the default style. */
const plainLines = (c: Context, t: Target): boolean =>
  t.story.story.blocks.some(
    (b) =>
      b.source.k === "p" &&
      b.body.k === "text" &&
      b.body.list === null &&
      b.body.text.trim() !== "" &&
      (b.source.para.styleId ?? c.wdoc.sheet.defaultParagraph) === c.wdoc.sheet.defaultParagraph,
  );

/**
 * The style a new list's item takes where the document has no item of its kind: the list style the file defines for it
 * (List Bullet, List Number); else none where the document's other items have none; else Word's List Paragraph. A
 * `fresh` line of another style than the default keeps that style, the body's own, where the file defines no list
 * style and no line of the body has the default one. An item turned from the other kind takes a list style only for
 * one that numbers itself: List Paragraph is of both kinds.
 */
function listedStyle(
  c: Context,
  t: Target,
  id: string,
  kind: ListKind,
  fresh: boolean,
  clauses: ReadonlySet<string>,
): ItemStyle | null {
  const sheet = c.wdoc.sheet;
  const plain = sheet.defaultParagraph ?? "";
  const turned = id !== plain && !fresh;
  if (turned && !numbersItself(sheet, id)) return null;
  const listed = findStyle(sheet, kind === "bullet" ? "List Bullet" : "List Number", "paragraph");
  if (listed.ok) return { id: listed.style.id, shown: paragraphStyleName(sheet, listed.style.id) };
  if (turned) return null;
  if (itemsStyle(c, t, null, clauses) === plain) return { id: plain, shown: paragraphStyleName(sheet, plain) };
  const word = listParagraph(sheet);
  const body = id !== plain && !plainLines(c, t);
  return body && word?.define !== undefined ? null : word;
}

/**
 * The style a paragraph takes as it starts a new list: the look of the document's own lists of its kind, those
 * numbered in its `form` first (a list typed 1. looks as the document's 1. list, not as its R1 list), so the items it
 * has keep theirs (no style where theirs have none), and never the look of its clauses (clauseStyles); with none of its
 * kind, that of the items of `like`, the list of the file the document was made like (list-beside.ts likeList), else
 * the one its list styles give it (listedStyle).
 * A style that does not give way (givesWay) stays, and the default is taken only by a `fresh` line.
 */
export function newItemStyle(
  c: Context,
  t: Target,
  p: WPara,
  kind: ListKind,
  form?: string,
  like: OwnList | null = null,
  fresh = false,
): ItemStyle | null {
  const sheet = c.wdoc.sheet;
  const plain = sheet.defaultParagraph ?? "";
  const id = p.styleId ?? plain;
  if (!givesWay(sheet, id, { fresh, turned: turnedFrom(c, t, kind) })) return null;
  const clauses = clausesOf(c, t, form);
  const own =
    (form === undefined ? undefined : itemsStyle(c, t, kind, clauses, form)) ??
    itemsStyle(c, t, kind, clauses) ??
    (like === null ? undefined : (like.style ?? plain));
  const word = listParagraph(sheet);
  const style =
    own === undefined
      ? listedStyle(c, t, id, kind, fresh, clauses)
      : own === word?.id
        ? word
        : { id: own, shown: paragraphStyleName(sheet, own) };
  return style === null || style.id === id || (style.id === plain && !fresh) ? null : style;
}
