// The copies' comments: each matched to the file's own by author, date and words, or new. A new comment is written
// whole as the copy holds it (its paragraphs and their look), with new ids: its w:id, its paragraphs' paraIds and its
// durableId; a reply keeps its thread, to the file's own comment when it answers one the file has; its done flag
// stays. A done flag a copy set on a comment the file has is set too. The same new comment in two copies is one.
import type { OpenDocument } from "@agentic-office/contracts";
import { mainDocumentPart, relationshipsOf } from "../opc/index.ts";
import { commentText } from "../projection/blocks.ts";
import {
  attr,
  children,
  namedPart,
  related,
  type CommentInfo,
  type Named,
  type WDoc,
} from "../wml/index.ts";
import { elementRange } from "../xml/index.ts";
import { initialsOf } from "../comments/look.ts";
import type { MarkedComment, NewComment } from "../comments/parts.ts";
import { DURABLE_LIMIT, HexIds, PARA_LIMIT, usedIds } from "../comments/ids.ts";
import type { CommentKey } from "./slots.ts";

const who = (wdoc: WDoc, c: CommentInfo): string =>
  `${c.author}\u0000${c.date}\u0000${commentText(wdoc, c.id)}`;

export interface CopyComments {
  readonly copy: number;
  readonly wdoc: WDoc;
  readonly doc: OpenDocument;
  /** The same in the file and the copies: `f<id>` for a comment the file has, else the copy's own. */
  readonly key: CommentKey;
  /** The file's id of each of the copy's comments the file has, by the copy's id. */
  readonly matched: ReadonlyMap<string, string>;
}

export const fileKey: CommentKey = (id) => `f${id}`;

export function copyComments(file: WDoc, copy: WDoc, doc: OpenDocument, k: number): CopyComments {
  const own = new Map([...file.comments.values()].map((c) => [who(file, c), c.id] as const));
  const matched = new Map<string, string>();
  for (const c of copy.comments.values()) {
    const id = own.get(who(copy, c));
    if (id !== undefined) matched.set(c.id, id);
  }
  return {
    copy: k,
    wdoc: copy,
    doc,
    key: (id) => (matched.has(id) ? `f${matched.get(id) ?? ""}` : `c${k}:${id}`),
    matched,
  };
}

/** A new comment the bring writes: the copy it came from, its id there, and its id in the file. */
export interface Brought {
  readonly copy: number;
  readonly from: CommentInfo;
  readonly id: string;
  readonly text: string;
}

/** The comments part of a document, named, or null. */
function commentsPart(doc: OpenDocument): Named | null {
  return namedPart(doc, related(relationshipsOf(doc, mainDocumentPart(doc)), "comments"));
}

/** The comment's element as the copy writes it, with its new id and new paraIds; and its last paragraph's paraId. */
function commentXml(
  doc: OpenDocument,
  from: CommentInfo,
  id: string,
  para: HexIds,
): { xml: string; paraId: string } | null {
  const n = commentsPart(doc);
  if (n === null) return null;
  const el = children(n, n.t.root).find(
    (c) => n.name[c] === "w:comment" && attr(n, c, "w", "id") === from.id,
  );
  if (el === undefined) return null;
  const r = elementRange(n.t, el);
  let last = "";
  const xml = n.t.source
    .slice(r.from, r.to)
    .replace(/^(<[^>]*?\s)w:id=(["'])[^"']*\2/u, `$1w:id="${id}"`)
    .replace(/(\sw14:(?:paraId|textId)=)(["'])[^"']*\2/gu, (_, name: string) => {
      const fresh = para.next(`${from.id}:${id}:${name}:${last}`);
      if (name.includes("paraId")) last = fresh;
      return `${name}"${fresh}"`;
    });
  return { xml, paraId: last };
}

export interface CommentWork {
  readonly added: NewComment[];
  readonly marked: MarkedComment[];
  /** Brought comments a reply to which could not be threaded: their copy and the copy's comment. */
  readonly orphans: { copy: number; from: CommentInfo }[];
}

/** A comment the bring writes itself: a left-out change's words, under that change's author and date. */
export interface Made {
  readonly id: string;
  readonly author: string;
  readonly date: string;
  readonly text: string;
}

/**
 * The parts' work for the brought comments, given their new ids in the order the copies hold them, the comments the
 * bring makes, and the done flags the copies set on the file's own comments.
 */
export function commentWork(
  fileDoc: OpenDocument,
  file: WDoc,
  copies: readonly CopyComments[],
  brought: readonly Brought[],
  made: readonly Made[],
): CommentWork {
  const used = usedIds(fileDoc);
  const para = new HexIds(used.para, PARA_LIMIT);
  const durable = new HexIds(used.durable, DURABLE_LIMIT);
  const added: NewComment[] = [];
  const orphans: CommentWork["orphans"] = [];
  const paraOf = new Map<string, string>();
  for (const b of brought) {
    const c = copies[b.copy];
    if (c === undefined) continue;
    const written = commentXml(c.doc, b.from, b.id, para);
    if (written === null || written.paraId === "") {
      orphans.push({ copy: b.copy, from: b.from });
      continue;
    }
    paraOf.set(`${b.copy}:${b.from.id}`, written.paraId);
    const up = b.from.replyTo;
    const fileUp = up === null ? undefined : c.matched.get(up);
    const parent =
      up === null
        ? null
        : fileUp !== undefined
          ? (file.comments.get(fileUp)?.paraId ?? "")
          : (paraOf.get(`${b.copy}:${up}`) ?? "");
    if (parent === "") {
      orphans.push({ copy: b.copy, from: b.from });
      continue;
    }
    added.push({
      id: b.id,
      author: b.from.author,
      initials: "",
      date: b.from.date,
      text: b.text,
      paraId: written.paraId,
      durableId: durable.next(`${b.copy}:${b.from.id}:${b.id}`),
      parent,
      done: b.from.resolved,
      xml: written.xml,
    });
  }
  for (const m of made)
    added.push({
      ...m,
      initials: initialsOf({ kind: "person", author: m.author }),
      paraId: para.next(`made:${m.id}`),
      durableId: durable.next(`made:${m.id}`),
      parent: null,
      done: false,
    });
  const marked: MarkedComment[] = [];
  for (const c of copies)
    for (const [copyId, fileId] of c.matched) {
      const mine = file.comments.get(fileId);
      if (
        c.wdoc.comments.get(copyId)?.resolved !== true ||
        mine === undefined ||
        mine.resolved ||
        mine.paraId === ""
      )
        continue;
      if (marked.some((m) => m.paraId === mine.paraId)) continue;
      marked.push({ paraId: mine.paraId, addParaIdAt: null, parent: null, done: true });
    }
  return { added, marked, orphans };
}
