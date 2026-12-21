// The comments a merge places: a copy's comment brought with a new id where its marks land, each once, and the ids the
// merge writes, above every id in the file, with whose copy each revision element is; and what the receipt counts of
// them, per copy and author.
import type { OpenDocument } from "@agentic-office/contracts";
import { commentText } from "../projection/blocks.ts";
import { revisionsOf, type RawEntry } from "../revisions/registry/index.ts";
import type { CommentInfo } from "../wml/index.ts";
import type { Atom } from "./atoms.ts";
import { rowMarkOf } from "./blocks.ts";
import type { Brought, CopyComments } from "./comments.ts";
import type { Count, Left } from "./report.ts";

/** The w:ids the bring writes, above every id in the file, and whose copy each revision element is. */
export class Ids {
  last: number;
  readonly owner: Map<number, number> = new Map();
  constructor(floor: number) {
    this.last = floor;
  }
  next(owner: number | null): number {
    this.last += 1;
    if (owner !== null) this.owner.set(this.last, owner);
    return this.last;
  }
}

/** A new comment a copy's marks name, while the marks are placed: its new id and the marks placed. */
export interface Candidate {
  readonly b: Brought;
  readonly placed: Set<string>;
}

export const commentWords = (c: CopyComments, from: CommentInfo): string => commentText(c.wdoc, from.id);

/** The copies' comments as the merge meets their marks: each brought once, under a new id, and those not brought. */
export class Comments {
  readonly byKey: Map<string, Candidate | null> = new Map();
  readonly byWho: Map<string, number> = new Map();
  readonly left: Left[] = [];
  brought: ReadonlySet<string> | null = null;
  /** The comments a place of their own is written for (stands.ts), by "copy:id": their copy's marks are not. */
  readonly apart: Set<string> = new Set();
  private readonly alike = new Map<string, number>();
  private readonly ids: Ids;
  private readonly copies: readonly CopyComments[];
  /** Whether a copy's comment, by "copy:id", is asked for. */
  readonly asked: (key: string) => boolean;

  constructor(ids: Ids, copies: readonly CopyComments[], asked: (key: string) => boolean) {
    this.ids = ids;
    this.copies = copies;
    this.asked = asked;
  }

  /** A copy's comment as one to bring; null for one the file has, an earlier copy's same one, or one not asked for. */
  candidate(k: number, id: string): Candidate | null {
    const key = `${k}:${id}`;
    const had = this.byKey.get(key);
    if (had !== undefined) return had;
    const c = this.copies[k];
    const from = c?.wdoc.comments.get(id);
    if (c === undefined || from === undefined || c.matched.has(id) || !this.asked(key)) {
      this.byKey.set(key, null);
      return null;
    }
    const text = commentWords(c, from);
    const said = `${from.author}\u0000${from.date}\u0000${text}`;
    // The second one a copy says alike is another comment, the same as an earlier copy's second.
    const alike = (this.alike.get(`${k}:${said}`) ?? 0) + 1;
    this.alike.set(`${k}:${said}`, alike);
    const who = `${alike}\u0000${said}`;
    const first = this.byWho.get(who);
    if (first !== undefined && first !== k) {
      this.left.push({ k: "comment", copy: k, author: from.author, text, why: "same", where: "" });
      this.byKey.set(key, null);
      return null;
    }
    this.byWho.set(who, k);
    const made: Candidate = {
      b: { copy: k, from, id: String(this.ids.next(null)), text },
      placed: new Set(),
    };
    this.byKey.set(key, made);
    return made;
  }

  /** A copy's comment mark with its new id, or null when its comment is not brought by it. */
  marked(k: number, id: string, kind: string, xml: string): string | null {
    const c = this.candidate(k, id);
    const key = `${k}:${id}`;
    if (c === null || this.apart.has(key) || (this.brought !== null && !this.brought.has(key)))
      return null;
    c.placed.add(kind);
    return xml.replace(/(\sw:id=)(["'])[^"']*\2/u, `$1"${c.b.id}"`);
  }

  mark(k: number): (a: Extract<Atom, { k: "mark" }>) => string | null {
    return (a) => this.marked(k, a.id ?? "", a.kind, a.xml);
  }
}

/**
 * The revisions as the folder lists them: each its own line, but the changes inside a row its author deletes, which
 * the row's line holds.
 */
export function listed(doc: OpenDocument): RawEntry[] {
  const raw = revisionsOf(doc);
  return raw.entries.filter((e) => {
    const n = raw.named.get(e.part);
    const el = e.elements[0]?.el ?? -1;
    if (n === undefined || n.name[n.t.parent[el] ?? -1] === "w:trPr") return true;
    for (let a = n.t.parent[el] ?? -1; a !== -1; a = n.t.parent[a] ?? -1) {
      if (n.name[a] !== "w:tr") continue;
      const m = rowMarkOf(n, a);
      return !(m !== null && m.kind === "del" && m.author === e.author && m.date === e.date);
    }
    return true;
  });
}

/** Per copy and author: the revisions brought, as the folder lists them, and the comments. */
export function countsOf(
  doc: OpenDocument,
  ids: Ids,
  added: readonly { id: string }[],
  kept: readonly Candidate[],
): Count[] {
  const out = new Map<
    string,
    { copy: number; author: string; changes: number; comments: number }
  >();
  const at = (copy: number, author: string) => {
    const key = `${copy}\u0000${author}`;
    let c = out.get(key);
    if (c === undefined) out.set(key, (c = { copy, author, changes: 0, comments: 0 }));
    return c;
  };
  for (const e of listed(doc)) {
    const owner = ids.owner.get(Number(e.key.slice(4)));
    if (owner !== undefined) at(owner, e.author).changes++;
  }
  for (const a of added) {
    const c = kept.find((x) => x.b.id === a.id);
    if (c !== undefined) at(c.b.copy, c.b.from.author).comments++;
  }
  return [...out.values()].sort((a, b) => a.copy - b.copy);
}
