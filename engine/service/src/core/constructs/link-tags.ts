// A link's markup, taken as the tags before its words and after them, in each form a file holds one: a w:hyperlink, a
// simple HYPERLINK field, and a complex one, whose tags are the runs that hold its codes. A link some of whose words
// go to another link, or to none, keeps its tags around each stretch left to it.
import type { RefusalReason } from "@agentic-office/contracts";
import type { LinkTarget } from "@agentic-office/types";
import { deletedSimpleCodes, deletedSource } from "../revisions/write/runs.ts";
import { wAt } from "../revisions/write/xml.ts";
import { children, retargetedCode, type Named, type Revision } from "../wml/index.ts";
import {
  attributesOf,
  elementRange,
  escapeAttribute,
  escapeText,
  localName,
  tagName,
  tokenText,
  type XmlSplice,
} from "../xml/index.ts";
import { edgeAt, rangeOf, wrappersIn, type Edge, type Wrapper } from "./edges.ts";
import { issue, type Words } from "./words.ts";
import { linkOpen, type Markup } from "./xml.ts";

export type LinkPiece = Extract<Wrapper, { k: "link" }>;
export interface Span {
  readonly from: number;
  readonly to: number;
}
/** Where a link's tag goes, and the pending insertions it stands in, innermost first, which hold no link. */
export interface LinkTag {
  readonly edge: Edge;
  readonly split: readonly number[];
}

/** A link target as the reader shows it: the relationship's target, or "#" and a bookmark. */
export const targetText = (t: LinkTarget): string => ("url" in t ? t.url : `#${t.bookmark}`);
export const targetOf = (link: string): LinkTarget =>
  link.startsWith("#") ? { bookmark: link.slice(1) } : { url: link };

const tokenRange = (n: Named, i: number): Span => ({
  from: n.t.start[i] ?? 0,
  to: n.t.start[i + 1] ?? n.t.source.length,
});
const isRuns = (n: Named, l: LinkPiece): boolean => n.name[l.at] === "w:r";

/** The source ranges of a link's tags, before its words and after them. */
export function tagRanges(n: Named, l: LinkPiece): { readonly open: Span; readonly close: Span } {
  if (l.field === undefined || !isRuns(n, l))
    return { open: tokenRange(n, l.at), close: tokenRange(n, n.t.pair[l.at] ?? l.at) };
  return {
    open: { from: n.t.start[l.at] ?? 0, to: elementRange(n.t, l.field.last).to },
    close: elementRange(n.t, l.field.end),
  };
}

/** The paragraph's links that show some of the words. */
export const linksOver = (w: Words): LinkPiece[] =>
  wrappersIn(w.para.pieces).filter((p): p is LinkPiece => {
    const r = p.k === "link" ? rangeOf(w, p) : null;
    return r !== null && r.from < w.span.to && w.span.from < r.to;
  });

/** The stretches of `whole` that no span takes. */
export function restOf(whole: Span, spans: readonly Span[]): Span[] {
  const out: Span[] = [];
  let at = whole.from;
  for (const s of [...spans].sort((a, b) => a.from - b.from)) {
    if (s.from > at) out.push({ from: at, to: Math.min(s.from, whole.to) });
    at = Math.max(at, s.to);
  }
  if (at < whole.to) out.push({ from: at, to: whole.to });
  return out;
}

const LINK_PARENTS = new Set(["w:p", "w:sdtContent", "w:smartTag", "w:customXml", "w:fldSimple"]);

/**
 * The tags around a stretch of a paragraph whose links `over` lose theirs, or the refusal: both must stand in one
 * element that may hold a link, a pending insertion around one split there.
 */
export function tagsAround(
  w: Words,
  span: Span,
  over: readonly LinkPiece[],
  own: (r: Revision) => boolean,
  path: string,
): { readonly open: LinkTag; readonly close: LinkTag } | RefusalReason {
  const n = w.n;
  const gone = new Set(over.map((l) => l.at));
  const e = { words: w, own: (r: Revision) => r.kind === "ins" || own(r), path };
  const tag = (
    pos: number,
    side: "open" | "close",
  ): (LinkTag & { level: number }) | RefusalReason => {
    const edge = edgeAt(e, pos, side);
    if (!("k" in edge)) return edge;
    const split: number[] = [];
    let level = edge.parent;
    while (n.name[level] === "w:ins" || gone.has(level)) {
      if (n.name[level] === "w:ins") split.push(level);
      level = n.t.parent[level] ?? -1;
    }
    return { edge, split, level };
  };
  const open = tag(span.from, "open");
  if (!("edge" in open)) return open;
  const close = tag(span.to, "close");
  if (!("edge" in close)) return close;
  if (open.level !== close.level || !LINK_PARENTS.has(n.name[open.level] ?? ""))
    return issue(
      `${path}.expect`,
      "the words cross the edge of a content control, a field or a pending change",
      "words wholly inside it, or words around it whole",
    );
  return { open, close };
}

/** A start tag with its attributes of these local names replaced by `next`'s, or left out where `next` has none. */
function withAttributes(
  n: Named,
  el: number,
  drop: (local: string, value: string) => boolean,
): string {
  const tag = tokenText(n.t, el);
  const from = n.t.start[el] ?? 0;
  let out = "";
  let at = 0;
  for (const a of attributesOf(n.t, el)) {
    if (!drop(localName(a.name), a.raw)) continue;
    const start = tag.lastIndexOf(a.name, a.valueStart - from);
    out += tag.slice(at, start).replace(/\s+$/u, "");
    at = a.valueEnd - from + 1;
  }
  return out + tag.slice(at);
}

/** The link given another target in place, the rest of what it says kept, but a tip that says its old address. */
export function retargetSplices(
  n: Named,
  m: Markup,
  l: LinkPiece,
  target: LinkTarget,
  rel: string | null,
): XmlSplice[] {
  if (l.field !== undefined) return retargetField(n, l, targetText(target));
  const old = escapeAttribute(l.target.split("#")[0] ?? "");
  const kept = withAttributes(
    n,
    l.at,
    (local, raw) =>
      ["id", "anchor", "history", "docLocation"].includes(local) ||
      (local === "tooltip" && old !== "" && raw.includes(old)),
  )
    .replace(/^<[^\s/>]+/u, "")
    .replace(/\s*\/?>$/u, "");
  return [{ ...tokenRange(n, l.at), text: `${linkOpen(m, target, rel).slice(0, -1)}${kept}>` }];
}

function retargetField(n: Named, l: LinkPiece, target: string): XmlSplice[] {
  const code = retargetedCode(l.field?.instr ?? "", target);
  if (!isRuns(n, l)) {
    const a = attributesOf(n.t, l.at).find((x) => localName(x.name) === "instr");
    return a === undefined
      ? []
      : [{ from: a.valueStart, to: a.valueEnd, text: escapeAttribute(code) }];
  }
  const out: XmlSplice[] = [];
  for (let i = l.at; i < (l.field?.last ?? l.at); i++) {
    if (n.name[i] !== "w:instrText") continue;
    const tag = tagName(n.t, i);
    const text = out.length === 0 ? escapeText(code) : "";
    out.push({ ...elementRange(n.t, i), text: `<${tag} xml:space="preserve">${text}</${tag}>` });
  }
  return out;
}

const STRIKES = new Set(["w:del", "w:moveFrom"]);

/**
 * A link's tags around a stretch of its struck words. A field's codes are struck with them, inside the deletion:
 * a field emptied by an accepted one would stay behind unseen, as an emptied w:hyperlink does not.
 */
function aroundStruck(n: Named, l: LinkPiece, first: number, last: number): XmlSplice[] {
  const { open, close } = tagRanges(n, l);
  const outer = { from: elementRange(n.t, first).from, to: elementRange(n.t, last).to };
  const inner = { from: tokenRange(n, first).to, to: n.t.start[n.t.pair[last] ?? last] ?? outer.to };
  const around = (at: Span, before: string, after: string): XmlSplice[] => [
    { from: at.from, to: at.from, text: before },
    { from: at.to, to: at.to, text: after },
  ];
  if (l.field === undefined || n.name[first] !== "w:del")
    return around(outer, n.t.source.slice(open.from, open.to), n.t.source.slice(close.from, close.to));
  if (!isRuns(n, l)) {
    const codes = deletedSimpleCodes(n, wAt(n.t, l.at), l.at);
    return around(inner, codes.open, codes.close);
  }
  const code = (from: number, to: number): string => deletedSource(n, from, (n.t.pair[to] ?? to) + 1);
  return around(inner, code(l.at, l.field.last), code(l.field.end, l.field.end));
}

/**
 * The link's tags taken off, its words kept. With `struck` they stay round its struck words, each stretch of which
 * is the link's still: a rejected deletion brings back the link's words in their link.
 */
export function untagSplices(n: Named, l: LinkPiece, struck: boolean): XmlSplice[] {
  const { open, close } = tagRanges(n, l);
  const holder = isRuns(n, l) ? (n.t.parent[l.at] ?? -1) : l.at;
  const inside = children(n, holder).filter((c) => {
    const at = n.t.start[c] ?? 0;
    return struck && at >= open.to && at < close.from;
  });
  const stretches: [number, number][] = [];
  for (const [k, c] of inside.entries()) {
    if (!STRIKES.has(n.name[c] ?? "")) continue;
    const last = stretches.at(-1);
    if (last !== undefined && last[1] === inside[k - 1] && n.name[last[1]] === n.name[c]) last[1] = c;
    else stretches.push([c, c]);
  }
  return [
    { ...open, text: "" },
    ...stretches.flatMap(([first, last]) => aroundStruck(n, l, first, last)),
    { ...close, text: "" },
  ];
}
