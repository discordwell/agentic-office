// What goes out of a long file with a line may be one half of something whose other half stays there, since the cut had a
// part of it: a bookmark, a comment's range, a field that runs over many lines. The half stays where its line was.
import type { OpenDocument } from "@agentic-office/contracts";
import { attr, namedPart, placesOf, related, type Named } from "../wml/index.ts";
import { mainDocumentPart, relationshipsOf } from "../opc/index.ts";
import { markupOf } from "./align.ts";

const endOf = (n: Named, el: number): number => n.t.pair[el] ?? el;
const isIn = (n: Named, some: readonly number[], at: number): boolean => some.some((el) => el <= at && at <= endOf(n, el));

const RANGES = ["bookmark", "commentRange", "moveFromRange", "moveToRange", "perm"];
const OTHER_HALF: ReadonlyMap<string, string> = new Map(RANGES.flatMap((x) => [[`w:${x}Start`, `w:${x}End`], [`w:${x}End`, `w:${x}Start`]] as const));

/** The starts and ends of ranges in the element `el`, whose other half is in none of those that go. */
export function marksLeft(n: Named, gone: readonly number[], el: number): string {
  let out = "";
  for (let i = el; i <= endOf(n, el); i++) {
    const other = OTHER_HALF.get(n.name[i] ?? "");
    const id = other === undefined ? undefined : attr(n, i, "w", "id");
    if (other === undefined || id === undefined) continue;
    const stays = (name: string): boolean => placesOf(n, name).some((at) => attr(n, at, "w", "id") === id && !isIn(n, gone, at));
    // A comment goes with its mark, and its range with it.
    if (stays(other) && (!other.startsWith("w:comment") || stays("w:commentReference"))) out += markupOf(n, i);
  }
  return out;
}

const MARK = /<w:(bookmark|commentRange)(Start|End)\b[^>]*?\sw:id="([^"]*)"[^>]*?(?:\/>|><\/w:\1\2>)/gu;

/**
 * What comes into a file without the marks whose other half is not in it: of a bookmark, or of a comment's range, whose
 * half stands in it from before, or whose comment has no mark there. `whole`: the text of the file with all that comes in.
 */
export function withoutLoneMarks(text: string, whole: string): string {
  return text.replace(MARK, (all, kind: string, half: string, id: string) => {
    const has = (tag: string): boolean => new RegExp(`<w:${tag}\\b[^>]*?\\sw:id="${id}"`, "u").test(whole);
    return has(`${kind}${half === "Start" ? "End" : "Start"}`) && (kind === "bookmark" || has("commentReference")) ? all : "";
  });
}

/** The marks that begin or end a comment's range in a file, whose own mark went with these elements. */
export function rangesLeft(n: Named, gone: readonly number[]): number[] {
  const idsOf = (stay: boolean): Set<string> => new Set(placesOf(n, "w:commentReference").filter((at) => isIn(n, gone, at) !== stay).map((at) => attr(n, at, "w", "id") ?? ""));
  const [went, stays] = [idsOf(false), idsOf(true)];
  if (went.size === 0) return [];
  return ["w:commentRangeStart", "w:commentRangeEnd"].flatMap((name) => placesOf(n, name)).filter((at) => {
    const id = attr(n, at, "w", "id") ?? "";
    return went.has(id) && !stays.has(id) && !isIn(n, gone, at);
  });
}

/** The marks that end a range in an element which begins outside it, and those of comments that begin right in the holder. */
export function openEnds(n: Named, el: number): { readonly ends: number; readonly starts: readonly number[] } {
  let ends = 0;
  const starts: number[] = [];
  for (let i = el; i <= endOf(n, el); i++) {
    const name = n.name[i] ?? "";
    if (name !== "w:bookmarkEnd" && name !== "w:commentRangeEnd") continue;
    const start = placesOf(n, name.replace("End", "Start")).find((at) => attr(n, at, "w", "id") === attr(n, i, "w", "id"));
    if (start !== undefined && isIn(n, [el], start)) continue;
    ends++;
    if (start !== undefined && name === "w:commentRangeEnd" && n.t.parent[start] === n.t.parent[el]) starts.push(start);
  }
  return { ends, starts };
}

/** The runs that begin, part or end a field whose other marks stay, by the element that goes with them. */
export function fieldLeft(n: Named, gone: readonly number[]): Map<number, string> {
  const open: { readonly el: number; readonly runs: number[]; parted: boolean }[] = [];
  const left = new Map<number, number[]>();
  const keep = (el: number, runs: readonly number[]): void => void left.set(el, [...(left.get(el) ?? []), ...runs]);
  for (const el of [...gone].sort((a, b) => a - b)) {
    for (let i = el; i <= endOf(n, el); i++) {
      const name = n.name[i];
      if (name !== "w:fldChar" && name !== "w:instrText") continue;
      const run = n.t.parent[i] ?? -1;
      const top = open.at(-1);
      const type = name === "w:instrText" ? "says" : attr(n, i, "w", "fldCharType");
      if (type === "begin") open.push({ el, runs: [run], parted: false });
      else if (top === undefined) keep(el, [run]);
      else if (type === "end") open.pop();
      else if (!top.parted) {
        if (top.el === el) top.runs.push(run);
        else keep(el, [run]);
        top.parted = type === "separate";
      }
    }
  }
  for (const f of open) keep(f.el, f.runs);
  return new Map([...left].map(([el, runs]) => [el, [...new Set(runs)].sort((a, b) => a - b).map((r) => markupOf(n, r)).join("")] as const));
}

/** The outermost fields that run over several paragraphs, as a table of contents does: the paragraph each begins in, and the one it ends in. */
export function longFields(n: Named): { readonly from: number; readonly to: number }[] {
  const paragraphOf = (i: number): number => {
    let el = i;
    while (el >= 0 && n.name[el] !== "w:p") el = n.t.parent[el] ?? -1;
    return el;
  };
  const out: { from: number; to: number }[] = [];
  const open: number[] = [];
  for (const i of placesOf(n, "w:fldChar")) {
    const type = attr(n, i, "w", "fldCharType");
    if (type === "begin") open.push(paragraphOf(i));
    const from = type === "end" ? open.pop() : undefined;
    if (from !== undefined && open.length === 0 && from !== paragraphOf(i)) out.push({ from, to: paragraphOf(i) });
  }
  return out;
}

/** How many comments a file has. */
export function commentsIn(doc: OpenDocument): number {
  const n = namedPart(doc, related(relationshipsOf(doc, mainDocumentPart(doc)), "comments"));
  return n === null ? 0 : placesOf(n, "w:comment").length;
}

/** The comments and notes whose mark the long file still has. */
export class Remarks {
  private readonly texts: readonly string[];
  private readonly comments: Named | null;
  private readonly ids: Named | null;

  /** `texts`: the parts of the file as they are to be. */
  constructor(texts: readonly string[], long: OpenDocument) {
    this.texts = texts;
    const rels = relationshipsOf(long, mainDocumentPart(long));
    this.comments = namedPart(long, related(rels, "comments"));
    this.ids = namedPart(long, related(rels, "commentsIds"));
  }

  /** Whether the text has the mark of a comment or a note. */
  has(what: "comment" | "footnote" | "endnote", id: string): boolean {
    const mark = new RegExp(`<(?:[\\w.-]+:)?${what}Reference\\s(?:[^>]*\\s)?(?:[\\w.-]+:)?id=["']${id}["']`, "u");
    return this.texts.some((t) => mark.test(t));
  }

  private commentOf(para: string): boolean {
    const n = this.comments;
    if (n === null) return false;
    const of = placesOf(n, "w:comment").find((c) => placesOf(n, "w:p").some((p) => c < p && p < endOf(n, c) && attr(n, p, "w14", "paraId") === para));
    return of !== undefined && this.has("comment", attr(n, of, "w", "id") ?? "");
  }

  /** Whether an element of a part of comments or notes, or of what is said of comments, belongs to a mark that stays. */
  stays(n: Named, el: number): boolean {
    const name = n.name[el] ?? "";
    if (name === "w:comment" || name === "w:footnote" || name === "w:endnote") return this.has(name.slice("w:".length) as "comment", attr(n, el, "w", "id") ?? "");
    const para = attr(n, el, "w15", "paraId") ?? attr(n, el, "w16cid", "paraId");
    if (para !== undefined) return this.commentOf(para);
    const durable = attr(n, el, "w16cex", "durableId");
    const { ids } = this;
    const of = durable === undefined || ids === null ? undefined : placesOf(ids, "w16cid:commentId").find((c) => attr(ids, c, "w16cid", "durableId") === durable);
    return ids !== null && of !== undefined && this.commentOf(attr(ids, of, "w16cid", "paraId") ?? "");
  }
}
