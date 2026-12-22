// The comments of a file ao set aside a change in (aside.ts), while each is as ao wrote it, by whose they are and
// their words, as a ↳ line shows them: that line says nothing of its being one, since a note in it is read as words
// of the comment, so what asks reads it from the file.
import { DEFAULT_LIMITS, openPackage } from "../opc/index.ts";
import { asideDate, commentText } from "../projection/blocks.ts";
import { readDocument, type CommentInfo, type WDoc } from "../wml/index.ts";
import { readAside, type Said } from "./aside.ts";

/** A set-aside change's comment: its author and words, whose change it is and what it changes. */
export interface SetAside {
  readonly author: string;
  readonly text: string;
  readonly reviewer: string;
  readonly said: Said;
}

/** The change a comment holds set aside and whose it is; null for any other, one a person edited or resolved too. */
export const asideIn = (
  wdoc: WDoc,
  c: CommentInfo,
): { readonly reviewer: string; readonly said: Said } | null =>
  asideDate(wdoc, c) === null
    ? null
    : readAside(commentText(wdoc, c.id), c.aside?.reviewer ?? null);

/** The file's set-aside changes; none in a file the reader refuses. */
export function setAsides(bytes: Uint8Array): SetAside[] {
  const opened = openPackage(bytes, DEFAULT_LIMITS);
  if (!opened.ok) return [];
  const wdoc = readDocument(opened.doc);
  return [...wdoc.comments.values()].flatMap((c) => {
    const a = asideIn(wdoc, c);
    return a === null ? [] : [{ author: c.author, text: commentText(wdoc, c.id), ...a }];
  });
}

/** The set-aside change a comment's ↳ line shows, by every author it can be read as naming and its words. */
export const asideNamed = (
  asides: readonly SetAside[],
  authors: readonly string[],
  text: string,
): SetAside | null => asides.find((a) => authors.includes(a.author) && a.text === text) ?? null;
