// The copies' comments: each matched to the file's own by author, date and words, or new. A new comment is written
// whole as the copy holds it (its paragraphs and their look), with new ids: its w:id, its paragraphs' paraIds and its
// durableId; a reply keeps its thread, to the file's own comment when it answers one the file has; its done flag
// stays. A done flag a copy set on a comment the file has is set too. The same new comment in two copies is one.
import type { OpenDocument } from "@agentic-office/contracts";
import { RelationshipIds } from "../opc/index.ts";
import { commentText } from "../projection/blocks.ts";
import { viewOf } from "../projection/view.ts";
import type { CommentInfo, WDoc } from "../wml/index.ts";
import { initialsOf } from "../comments/look.ts";
import type { MarkedComment, NewComment } from "../comments/parts.ts";
import { DURABLE_LIMIT, HexIds, PARA_LIMIT, usedIds } from "../comments/ids.ts";
import { commentsPart, commentsPartName, copiedComment, type CopyInto } from "./comment-xml.ts";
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

/** Each comment's quote, by id. */
export function quotes(doc: OpenDocument): Map<string, string> {
  const out = new Map<string, string>();
  for (const s of viewOf(doc).stories)
    for (const b of s.blocks)
      if (b.body.k === "text") for (const c of b.body.comments) out.set(c.id, c.quote);
  return out;
}

/** A document's comments by author, date and words: one entry each, or several said alike in several places. */
function byWho(wdoc: WDoc): Map<string, string[]> {
  const out = new Map<string, string[]>();
  for (const c of wdoc.comments.values())
    out.set(who(wdoc, c), [...(out.get(who(wdoc, c)) ?? []), c.id]);
  return out;
}

/**
 * The file's id of each of the copy's comments the file has, each of the file's taken once. Of comments one author
 * wrote alike in one minute, those on the same words go together, then the rest in their order.
 */
function matchedIds(file: WDoc, fileDoc: OpenDocument, copy: WDoc, doc: OpenDocument): Map<string, string> {
  const out = new Map<string, string>();
  const own = byWho(file);
  for (const [said, ids] of byWho(copy)) {
    const left = [...(own.get(said) ?? [])];
    const take = (id: string, k: number): void => {
      const [mine] = k < 0 ? [] : left.splice(k, 1);
      if (mine !== undefined) out.set(id, mine);
    };
    if (left.length > 0 && left.length + ids.length > 2) {
      const [ours, theirs] = [quotes(fileDoc), quotes(doc)];
      for (const id of ids)
        take(id, left.findIndex((x) => ours.get(x) === theirs.get(id)));
    }
    for (const id of ids) if (!out.has(id)) take(id, 0);
  }
  return out;
}

export function copyComments(
  file: WDoc,
  fileDoc: OpenDocument,
  copy: WDoc,
  doc: OpenDocument,
  k: number,
): CopyComments {
  const matched = matchedIds(file, fileDoc, copy, doc);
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

export interface CommentWork {
  readonly added: NewComment[];
  readonly marked: MarkedComment[];
  /** The brought comments whose picture or object, a part of the copy, is left out. */
  readonly pictureless: Brought[];
}

/** A comment the bring writes itself: a left-out change's words, under that change's author and date. */
export interface Made {
  readonly id: string;
  readonly author: string;
  readonly date: string;
  readonly text: string;
}

/** The comments of the file that a brought reply answers or a copy's done flag settles, each marked once. */
class Marks {
  readonly byId = new Map<string, MarkedComment>();
  private readonly para: HexIds;

  constructor(para: HexIds) {
    this.para = para;
  }

  /** The paraId the file's comment goes by, given one when it has none; null for a comment with no paragraph. */
  of(c: CommentInfo, done: true | null): string | null {
    const had = this.byId.get(c.id);
    const last = c.blocks.at(-1)?.at;
    if (had === undefined && c.paraId === "" && last === undefined) return null;
    const paraId = had?.paraId ?? (c.paraId === "" ? this.para.next(`file:${c.id}`) : c.paraId);
    this.byId.set(c.id, {
      paraId,
      addParaIdAt: c.paraId === "" ? (last ?? null) : null,
      parent: null,
      done: done ?? had?.done ?? null,
    });
    return paraId;
  }
}

/** The brought comments with each reply after the comment it answers, else as they stand. */
function parentsFirst(brought: readonly Brought[]): Brought[] {
  const out: Brought[] = [];
  const seen = new Set<Brought>();
  const add = (b: Brought): void => {
    if (seen.has(b)) return;
    seen.add(b);
    const up = brought.find((x) => x.copy === b.copy && x.from.id === b.from.replyTo);
    if (up !== undefined) add(up);
    out.push(b);
  };
  for (const b of brought) add(b);
  return out;
}

/**
 * The parts' work for the brought comments, given their new ids in the order the copies hold them, the comments the
 * bring makes, and the done flags the copies set on the file's own comments `doneAsked` takes.
 */
export function commentWork(
  fileDoc: OpenDocument,
  file: WDoc,
  copies: readonly CopyComments[],
  brought: readonly Brought[],
  made: readonly Made[],
  doneAsked: (c: CommentInfo) => boolean = () => true,
): CommentWork {
  const used = usedIds(fileDoc);
  const para = new HexIds(used.para, PARA_LIMIT);
  const durable = new HexIds(used.durable, DURABLE_LIMIT);
  const into: CopyInto = {
    part: commentsPart(fileDoc)?.n ?? null,
    name: commentsPartName(fileDoc),
    para,
    rels: new RelationshipIds(fileDoc),
  };
  const marks = new Marks(para);
  const added: NewComment[] = [];
  const pictureless: Brought[] = [];
  const paraOf = new Map<string, string>();
  const parentOf = (c: CopyComments, b: Brought): string | null => {
    const up = b.from.replyTo;
    if (up === null) return null;
    const mine = file.comments.get(c.matched.get(up) ?? "");
    return mine === undefined ? (paraOf.get(`${b.copy}:${up}`) ?? null) : marks.of(mine, null);
  };
  for (const b of parentsFirst(brought)) {
    const c = copies[b.copy];
    if (c === undefined) continue;
    const written = copiedComment(c.doc, b.from, b.id, into);
    paraOf.set(`${b.copy}:${b.from.id}`, written.paraId);
    if (written.pictureless) pictureless.push(b);
    added.push({
      id: b.id,
      author: b.from.author,
      initials: "",
      date: b.from.date,
      text: b.text,
      paraId: written.paraId,
      durableId: durable.next(`${b.copy}:${b.from.id}:${b.id}`),
      parent: parentOf(c, b),
      done: b.from.resolved,
      links: written.links,
      ...(written.xml === null ? {} : { xml: written.xml }),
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
  for (const c of copies)
    for (const [copyId, fileId] of c.matched) {
      const mine = file.comments.get(fileId);
      if (mine === undefined || mine.resolved || c.wdoc.comments.get(copyId)?.resolved !== true)
        continue;
      if (doneAsked(mine)) marks.of(mine, true);
    }
  return { added, marked: [...marks.byId.values()], pictureless };
}
