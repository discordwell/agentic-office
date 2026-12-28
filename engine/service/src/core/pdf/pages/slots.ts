// Where each listed page of a page list is written from: the file itself, or an attached file; and for each such source
// the pages of its file with the page of the result each one gives.
import type { FileId, ListedPage, ObjRef, PageTurn } from "@agentic-office/types";
import type { FormOwn, ObjectDoc } from "../objects/index.ts";
import { pageTree, type PageNode } from "../read/index.ts";
import type { About } from "./about.ts";

export interface PagesSource {
  /** The name a receipt gives it: the file's name. */
  readonly name: string;
  readonly doc: ObjectDoc;
  /** What its form itself sets each box (read/form-own.ts); absent, its boxes are as the form sets them. */
  readonly form?: FormOwn;
  /** A new page with nothing on it (blank.ts), which no receipt names as a file. */
  readonly blank?: true;
  /** A bookmark of this title leads to its first page, and its own bookmarks stand under that. */
  readonly bookmark?: string;
}

export interface PagesInput {
  /** The file the pages are written into, whose catalog and object numbers the result keeps; null for a new file. */
  readonly own: PagesSource | null;
  readonly attached: ReadonlyMap<FileId, PagesSource>;
  readonly pages: readonly ListedPage[];
  /** What a new file says of itself; left out, what its first file says. */
  readonly about?: About;
}

/** `at`: the listed page's index. */
export type PagesRefusal =
  | { readonly why: "empty" }
  | { readonly why: "no_file"; readonly at: number; readonly file: string }
  | {
      readonly why: "no_page";
      readonly at: number;
      readonly file: string | null;
      readonly page: string;
      readonly count: number;
    }
  /** The file's own page listed again: its objects keep their numbers, so it is written once. */
  | { readonly why: "twice"; readonly at: number; readonly first: number };


/** A source of the result: "own", or an attached file's id, with a number after it where a page of it is listed again. */
export type Key = "own" | FileId;

export interface Slot {
  readonly key: Key;
  readonly node: PageNode;
  readonly turn: PageTurn;
  /** The page's reference in the result. */
  to: ObjRef;
}

/** One source of the result: its file's pages, each to the page it gives there or null. */
export interface Part {
  readonly key: Key;
  readonly src: PagesSource;
  readonly nodes: readonly PageNode[];
  readonly pages: Map<ObjRef, ObjRef | null>;
  /** `pages`, and where the source is a file listed again, the pages its first listing gives: where a link goes. */
  readonly reach: Map<ObjRef, ObjRef | null>;
}

export const partOf = (key: Key, src: PagesSource): Part => {
  const nodes = pageTree(src.doc);
  const none = nodes.map((n) => [n.ref, null] as const);
  return { key, src, nodes, pages: new Map(none), reach: new Map(none) };
};

/**
 * Each listed page and the source it is written from. An attached file's page listed again is one more source of that
 * file, copied apart, as a divider page between chapters is.
 */
export function slotsOf(input: PagesInput, parts: Map<Key, Part>): Slot[] | PagesRefusal {
  if (input.pages.length === 0) return { why: "empty" };
  const before = new Map<string, number[]>();
  const slots: Slot[] = [];
  for (const [i, listed] of input.pages.entries()) {
    const file: Key = "own" in listed ? "own" : listed.file;
    const src = file === "own" ? input.own : (input.attached.get(file) ?? null);
    if (src === null) return { why: "no_file", at: i, file: file === "own" ? "" : file };
    const page = "own" in listed ? listed.own : String(listed.page);
    const [first, ...more] = before.get(`${file}|${page}`) ?? [];
    if (first !== undefined && file === "own") return { why: "twice", at: i, first };
    before.set(`${file}|${page}`, [...(first === undefined ? [] : [first, ...more]), i]);
    const key = first === undefined ? file : (`${file}\u0000${more.length + 2}` as FileId);
    const part = parts.get(key) ?? partOf(key, src);
    parts.set(key, part);
    const node =
      "own" in listed ? part.nodes.find((n) => n.key === listed.own) : part.nodes[listed.page - 1];
    if (node === undefined)
      return { why: "no_page", at: i, file: file === "own" ? null : src.name, page, count: part.nodes.length };
    slots.push({ key, node, turn: listed.turn, to: node.ref });
  }
  return slots;
}

/** Sets each part's page of the result, then each part's reach, from the slots' references. */
export function placePages(slots: readonly Slot[], parts: ReadonlyMap<Key, Part>): void {
  for (const s of slots) {
    parts.get(s.key)?.pages.set(s.node.ref, s.to);
    parts.get(s.key)?.reach.set(s.node.ref, s.to);
  }
  for (const [key, part] of parts) {
    const first = parts.get(key.split("\u0000")[0] as Key);
    if (first === undefined || first === part) continue;
    for (const [ref, to] of first.pages) if (part.reach.get(ref) === null) part.reach.set(ref, to);
  }
}
