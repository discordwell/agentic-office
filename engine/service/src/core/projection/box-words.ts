// The words of a text box or a block content control as its line shows them: each paragraph's as a reader sees it, once
// its pending changes are accepted, a table's cell by cell, and those of a box inside it after the paragraph that
// holds it. A link shows as [words](address), a field its stored result, a check box the sign of its state, an older
// list its choice, and a tab or a line break is a space. A paragraph with no words is left out. A paragraph of a text box itself that is text and links alone is plain: a save
// can change its words, and where its links lead, by the line (constructs/box.ts), in each form the file holds the box
// in.
import { BOX_OFF, BOX_ON, linkedForm, linkedWords, wordsAlone, type LinkedWords } from "@agentic-office/contracts/marks";
import { removes } from "../revisions/read/shape.ts";
import {
  blockReader,
  children,
  FieldReader,
  otherForm,
  outermost,
  readBlocks,
  type Named,
  type ObjectPiece,
  type Piece,
  type Story,
  type WBlock,
  type WDoc,
  type WPara,
} from "../wml/index.ts";
import type { ViewBody } from "./model.ts";
import { rowDeleted } from "./table-view.ts";

type LinkPiece = Extract<Piece, { k: "link" }>;

/** One paragraph's words as its object's line shows them. */
export interface BoxPart {
  readonly words: string;
  readonly para: WPara;
  /** The links `words` shows, in order. */
  readonly links: readonly LinkPiece[];
  /** The object's own paragraph, of text, tabs, line breaks and links alone, in words its quotes can hold. */
  readonly plain: boolean;
}

/** Signs a line writes otherwise, or that would end its quotes or its token. */
export const UNQUOTABLE: RegExp = /[⟦⟧⇥↵\r\n\t]|" · "/u;

const signOf = (checked: boolean): string => (checked ? BOX_ON : BOX_OFF);

function wordsOf(pieces: readonly Piece[]): string {
  return pieces
    .map((p): string => {
      if (p.k === "mark") return "";
      if (p.k === "link") return wordsOf(p.children);
      if (removes(p.revs)) return "";
      if (p.k === "control") return p.props.box === null ? wordsOf(p.children) : signOf(p.props.box.checked);
      if (p.k === "field") return p.box !== undefined ? signOf(p.box) : p.form?.k === "list" ? (p.form.entries[p.form.chosen] ?? "") : wordsOf(p.result);
      if (p.props.vanish === true || p.k === "object") return "";
      return p.k === "text" ? p.text : " ";
    })
    .join("");
}

const isText = (p: Piece): boolean =>
  p.k === "mark" ||
  (p.k === "link" && p.children.every(isText)) ||
  ((p.k === "text" || p.k === "tab" || p.k === "break") && p.props.vanish !== true);

/**
 * A paragraph's words with its links, and the links; its words alone where they hold signs that would be read as a
 * link, or a link that would be read as another. `read`: the quotes read back as the paragraph is.
 */
function quoted(pieces: readonly Piece[]): Pick<BoxPart, "words" | "links"> & { readonly read: boolean } {
  const links = pieces.filter((p): p is LinkPiece => p.k === "link" && wordsOf(p.children) !== "");
  const is = pieces.map((p): LinkedWords => ({ words: wordsOf([p]), target: p.k === "link" ? p.target : null }));
  const alone = wordsOf(pieces).trim();
  const words = linkedForm(is.filter((s) => s.words !== "")).trim();
  const back = linkedWords(words).filter((s) => s.target !== null);
  const read =
    wordsAlone(words).trim() === alone &&
    back.length === links.length &&
    back.every((s, k) => s.target === links[k]?.target && s.words === wordsOf(links[k]?.children ?? []));
  return read ? { words, links, read } : { words: alone, links: [], read };
}

const boxesIn = (pieces: readonly Piece[]): (readonly WBlock[])[] =>
  pieces.flatMap((p) => (p.k === "object" && !removes(p.revs) && p.inner.length > 0 ? [p.inner] : []));

/** The parts of an object's blocks in reading order. `own`: the paragraphs among them are its own. */
export function boxParts(blocks: readonly WBlock[], own = true): BoxPart[] {
  return blocks.flatMap((b) => {
    if (b.k === "sdt") return boxParts(b.blocks, false);
    if (b.k === "tbl")
      return b.rows.flatMap((r) =>
        rowDeleted(r)
          ? []
          : r.cells.flatMap((c) => (c.vmerge === "continue" ? [] : boxParts(c.blocks, false))),
      );
    const { words, links, read } = quoted(b.pieces);
    const plain = own && read && b.pieces.every(isText) && !UNQUOTABLE.test(words);
    return [
      ...(words === "" ? [] : [{ words, para: b, links, plain }]),
      ...boxesIn(b.pieces).flatMap((x) => boxParts(x, false)),
    ];
  });
}

export const boxWords = (blocks: readonly WBlock[]): string[] =>
  boxParts(blocks).map((p) => p.words);

export const isTextBox = (body: ViewBody): body is Extract<ViewBody, { k: "opaque" }> =>
  body.k === "opaque" && body.construct === "textbox";

/** The links a text box's line shows, in order; none for any other block. */
export const boxLinks = (body: ViewBody): { readonly words: string; readonly target: string }[] =>
  (isTextBox(body) ? (body.words ?? []) : [])
    .flatMap(linkedWords)
    .flatMap(({ words, target }) => (target === null ? [] : [{ words, target }]));

/**
 * What a block reads, as the checks compare it: its text, or a text box's words, a paragraph a line; else nothing.
 * Where a link leads is no text of it.
 */
export function shownText(body: ViewBody): string {
  if (body.k === "text") return body.text;
  return isTextBox(body) ? (body.words ?? []).map(wordsAlone).join("\n") : "";
}

/** The forms beside the one that is read of what the object stands in (mc:AlternateContent), nearest first. */
function formsBeside(n: Named, el: number): number[] {
  const out: number[] = [];
  for (let at = n.t.parent[el] ?? -1; at >= 0 && n.name[at] !== "w:p"; at = n.t.parent[at] ?? -1)
    if (n.name[at] === "mc:AlternateContent") out.push(...children(n, at).filter((c) => otherForm(n, c)));
  return out;
}

/** Whether a part of the object, not the whole, has a second form with a text box of its own. */
function partInTwoForms(n: Named, el: number): boolean {
  for (let at = el; at < (n.t.pair[el] ?? el); at++)
    if (n.name[at] !== "" && otherForm(n, at) && outermost(n, at, "w:txbxContent").length > 0) return true;
  return false;
}

/** A text box's blocks in every form the file holds it in, the one that is read first. */
export function boxBlocks(
  { named: n, rels }: Pick<Story, "named" | "rels">,
  wdoc: WDoc,
  piece: ObjectPiece,
): readonly (readonly WBlock[])[] {
  const reader = blockReader(n, wdoc.sheet, rels, new FieldReader(n));
  const beside = formsBeside(n, piece.el).map((form) => outermost(n, form, "w:txbxContent").flatMap((c) => readBlocks(reader, c)));
  return [piece.inner, ...beside];
}

/**
 * A text box's parts in every form the file holds it in, the one that is read first, where all show the same words in
 * the same paragraphs; else the one that is read alone, none of it plain.
 */
export function boxForms(
  story: Pick<Story, "named" | "rels">,
  wdoc: WDoc,
  piece: ObjectPiece,
): readonly (readonly BoxPart[])[] {
  const n = story.named;
  const [read = [], ...beside] = boxBlocks(story, wdoc, piece).map((blocks) => boxParts(blocks));
  const alike = beside.every(
    (parts) => parts.length === read.length && parts.every((p, k) => wordsAlone(p.words) === wordsAlone(read[k]?.words ?? "")),
  );
  return alike && !partInTwoForms(n, piece.el)
    ? [read, ...beside]
    : [read.map((p) => ({ ...p, plain: false }))];
}

/** Which of a text box's parts, from 0, a save can change: those plain in every form, with the same links. */
export const plainParts = (forms: readonly (readonly BoxPart[])[]): number[] =>
  (forms[0] ?? []).flatMap(({ words }, k) =>
    forms.every((parts) => parts[k]?.plain === true && parts[k].words === words) ? [k] : [],
  );
