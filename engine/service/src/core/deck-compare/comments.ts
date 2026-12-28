// A slide's comments, of the old kind and of PowerPoint 2021's, each answer beside the one it answers, and the two
// slides' compared. The old kind numbers a comment by its author; the new one gives it an id of its own.
import type { PartName } from "@agentic-office/types";
import { relationshipsOf } from "../opc/index.ts";
import type { SlideModel } from "../pml/index.ts";
import { attr, bool, descendants } from "../pml/xml.ts";
import { childElements, localName, tagName, textContent } from "../xml/access.ts";
import type { XmlTokens } from "../xml/tokenize.ts";
import type { SideCtx } from "./ctx.ts";
import { relKind } from "./side.ts";

export interface CommentAt {
  readonly kind: "old" | "new";
  readonly part: PartName;
  readonly el: number;
  /** What tells it from every other in its deck. */
  readonly key: string;
  readonly author: string;
  readonly date: string;
  readonly text: string;
  readonly settled: boolean;
  /** The key of the one it answers. */
  readonly answers: string | null;
  /** The shapes of the slide it is on, by their ids. */
  readonly on: readonly number[];
}
export interface CommentDiff {
  readonly a: CommentAt | null;
  readonly b: CommentAt | null;
}

export const MODERN = "http://schemas.microsoft.com/office/2018/10/relationships/comments";
export const isModern = (type: string): boolean => type === MODERN;

/** The deck's authors of comments by the id a comment names them with, of both kinds. */
export function authorsOf(side: SideCtx): ReadonlyMap<string, string> {
  const out = new Map<string, string>();
  for (const r of relationshipsOf(side.s.doc, side.s.deck.part)) {
    if (r.part === null || !["commentAuthors", "authors"].includes(relKind(r.type))) continue;
    const t = side.tokens(r.part);
    for (const el of childElements(t, t.root)) out.set(attr(t, el, "id") ?? "", attr(t, el, "name") ?? "");
  }
  return out;
}

const child = (t: XmlTokens, el: number, name: string): number | undefined => childElements(t, el).find((c) => localName(tagName(t, c)) === name);
const inside = (t: XmlTokens, el: number, name: string): number[] => {
  const out: number[] = [];
  for (const c of childElements(t, el)) {
    if (localName(tagName(t, c)) === name) out.push(c);
    out.push(...inside(t, c, name));
  }
  return out;
};
const A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main";
function bodyWords(t: XmlTokens, el: number): string {
  const body = child(t, el, "txBody");
  return body === undefined ? "" : descendants(t, body, "p", A_NS).map((p) => descendants(t, p, "t", A_NS).map((r) => textContent(t, r)).join("")).join("↵");
}

function oldOnes(side: SideCtx, part: PartName, names: ReadonlyMap<string, string>): CommentAt[] {
  const t = side.tokens(part);
  const key = (author: string, idx: string): string => `${names.get(author) ?? author} ${idx}`;
  return childElements(t, t.root).map((el): CommentAt => {
    const [author, idx] = [attr(t, el, "authorId") ?? "", attr(t, el, "idx") ?? ""];
    const parent = inside(t, el, "parentCm")[0];
    const text = child(t, el, "text");
    return {
      kind: "old",
      part,
      el,
      key: key(author, idx),
      author: names.get(author) ?? "",
      date: attr(t, el, "dt") ?? "",
      text: text === undefined ? "" : textContent(t, text).replace(/\r?\n/gu, "↵"),
      settled: inside(t, el, "presenceInfo").length > 0 ? false : bool(attr(t, el, "done"), false),
      answers: parent === undefined ? null : key(attr(t, parent, "authorId") ?? "", attr(t, parent, "idx") ?? ""),
      on: [],
    };
  });
}

function newOnes(side: SideCtx, part: PartName, names: ReadonlyMap<string, string>): CommentAt[] {
  const t = side.tokens(part);
  const one = (el: number, answers: string | null): CommentAt => ({
    kind: "new",
    part,
    el,
    key: attr(t, el, "id") ?? "",
    author: names.get(attr(t, el, "authorId") ?? "") ?? "",
    date: attr(t, el, "created") ?? "",
    text: bodyWords(t, el),
    settled: ["resolved", "closed"].includes(attr(t, el, "status") ?? ""),
    answers,
    on: childElements(t, el)
      .filter((c) => !["replyLst", "txBody"].includes(localName(tagName(t, c))))
      // The shape itself first, before the groups that hold it, whatever kind of shape.
      .flatMap((c) => ["spMk", "picMk", "graphicFrameMk", "cxnSpMk", "inkMk", "grpSpMk"].flatMap((mk) => inside(t, c, mk).toReversed().map((m) => Number(attr(t, m, "id"))))),
  });
  return childElements(t, t.root).flatMap((el) => {
    const top = one(el, null);
    const list = child(t, el, "replyLst");
    return [top, ...(list === undefined ? [] : childElements(t, list).map((r) => ({ ...one(r, top.key), on: top.on })))];
  });
}

/** The parts of a slide that hold its comments. */
export const commentParts = (side: SideCtx, slide: SlideModel): PartName[] =>
  relationshipsOf(side.s.doc, slide.part).flatMap((r) => (r.part !== null && relKind(r.type) === "comments" ? [r.part] : []));

export function commentsOf(side: SideCtx, slide: SlideModel, names: ReadonlyMap<string, string>): CommentAt[] {
  return relationshipsOf(side.s.doc, slide.part).flatMap((r) => {
    if (r.part === null || relKind(r.type) !== "comments") return [];
    return isModern(r.type) ? newOnes(side, r.part, names) : oldOnes(side, r.part, names);
  });
}

/** Whether two comments are one: by its id, or of the old kind by its author's count and, as both hands count on, its date or words. */
export const isSame = (x: CommentAt, y: CommentAt): boolean => x.key === y.key && x.author === y.author && (x.kind === "new" || x.date === y.date || x.text === y.text);

/** The comments that differ, by their keys, then, where a program gave them others, by their author and words. */
export function compareComments(xs: readonly CommentAt[], ys: readonly CommentAt[]): CommentDiff[] {
  const pairs = new Map<CommentAt, CommentAt>();
  const rest = new Set(ys);
  const pair = (same: (x: CommentAt, y: CommentAt) => boolean): void => {
    for (const x of xs) {
      const y = pairs.has(x) ? undefined : [...rest].find((q) => same(x, q));
      if (y === undefined) continue;
      pairs.set(x, y);
      rest.delete(y);
    }
  };
  pair(isSame);
  pair((x, y) => x.author === y.author && x.text === y.text);
  return [
    ...xs.flatMap((x): CommentDiff[] => {
      const y = pairs.get(x);
      return y !== undefined && y.text === x.text && y.settled === x.settled ? [] : [{ a: x, b: y ?? null }];
    }),
    ...[...rest].map((y) => ({ a: null, b: y })),
  ];
}
