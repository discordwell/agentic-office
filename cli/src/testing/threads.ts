// The commentsExtended part of a Word test file: which comment answers which, and which are done.
import { readFileSync, writeFileSync } from "node:fs";
import {
  CONTENT_TYPES_PART,
  DEFAULT_LIMITS,
  openPackage,
  partXml,
  replaceParts,
  savePackage,
} from "@agentic-office/service/core";
import type { PartName } from "@agentic-office/types";

/** The entry of the comment whose last paragraph has this id. */
export const ex = (para: string, done: boolean, parent?: string): string =>
  `<w15:commentEx w15:paraId="${para}"${parent === undefined ? "" : ` w15:paraIdParent="${parent}"`} w15:done="${done ? 1 : 0}"/>`;

/** The file with a commentsExtended part of these entries, as Word writes threads and done flags. */
export function withThreads(file: string, entries: string): void {
  const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS);
  if (!opened.ok) throw new Error(opened.refusal.detail);
  const text = (part: PartName): string => {
    const read = partXml(opened.doc, part);
    return read?.ok === true ? read.xml.text : "";
  };
  const before = (s: string, add: string): string =>
    `${s.slice(0, s.lastIndexOf("</"))}${add}${s.slice(s.lastIndexOf("</"))}`;
  const rels = "/word/_rels/document.xml.rels" as PartName;
  const r2 = replaceParts(opened.doc, [
    {
      part: "/word/commentsExtended.xml" as PartName,
      text: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w15:commentsEx xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml">${entries}</w15:commentsEx>`,
    },
    {
      part: rels,
      text: before(
        text(rels),
        '<Relationship Id="rIdThreads1" Type="http://schemas.microsoft.com/office/2011/relationships/commentsExtended" Target="commentsExtended.xml"/>',
      ),
    },
    {
      part: CONTENT_TYPES_PART,
      text: before(
        text(CONTENT_TYPES_PART),
        '<Override PartName="/word/commentsExtended.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.commentsExtended+xml"/>',
      ),
    },
  ]);
  if (!r2.ok) throw new Error(r2.refusal.detail);
  writeFileSync(file, savePackage(r2.doc));
}

/** The file with a relationship of its comments part to this address, as a link in a comment names one. */
export function withCommentLink(file: string, id: string, url: string): void {
  const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS);
  if (!opened.ok) throw new Error(opened.refusal.detail);
  const r = replaceParts(opened.doc, [
    {
      part: "/word/_rels/comments.xml.rels" as PartName,
      text: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="${id}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="${url}" TargetMode="External"/></Relationships>`,
    },
  ]);
  if (!r.ok) throw new Error(r.refusal.detail);
  writeFileSync(file, savePackage(r.doc));
}
