// Whole paragraphs as tracked changes: a new paragraph is its runs inside a w:ins and its mark marked inserted; a
// deleted one has every run inside a w:del and its mark marked deleted (ECMA-376 17.13.5). Accepting either is what
// direct mode writes (revisions/write/review.ts).
import type { TurnStamp } from "@agentic-office/types";
import { child, children, type Named } from "../../wml/index.ts";
import { withCopies, type FieldCopy } from "../../ops/field-copy.ts";
import { firstRun, tabRunLooks } from "../../ops/usual.ts";
import { KEPT_OF_RUN, NOT_COPIED_LOOK, runText, withFormat, type RunFormat } from "./format.ts";
import {
  elementRange,
  escapeAttribute,
  spliceXml,
  TOKEN,
  tokenText,
  type XmlSplice,
} from "../../xml/index.ts";
import type { RevisionIds } from "./ids.ts";
import { moveRange } from "./moves.ts";
import { ownRuns } from "./own-runs.ts";
import { earlier } from "./props.ts";
import {
  closeRevision,
  insertedControl,
  markRevision,
  openRevision,
  runContent,
  wAt,
  type RevisionTag,
  type W,
} from "./xml.ts";

const MARK_REVISIONS = new Set(["w:ins", "w:del", "w:moveFrom", "w:moveTo", "w:rPrChange"]);
const NOT_COPIED = new Set(["w:rPr", "w:sectPr", "w:pPrChange"]);
const REMOVING = new Set(["w:del", "w:moveFrom"]);

/**
 * What a new paragraph takes its properties from: a w:p, none, or a paragraph style (null: the default) with the
 * direct look most of its paragraphs carry (ops/usual.ts): pPr children after w:pStyle, and its runs' properties.
 */
export type ParagraphLike =
  | number
  | null
  | {
      readonly style: string | null;
      readonly look?: {
        readonly pPr: string;
        readonly run: readonly { readonly name: string; readonly xml: string }[];
        /** Each tab's own run look (ops/usual.ts tabLook). */
        readonly tab?: readonly { readonly name: string; readonly xml: string }[];
      };
    };
interface Copied {
  readonly pPr: string;
  readonly mark: string;
  /** The text's run properties: a copied paragraph's text's look, else its mark's. */
  readonly run: Look;
  /** Those a marked piece's format is set on: the same with the marks (bold, italic …) of the paragraph's mark. */
  readonly under: Look;
}
type Look = readonly { readonly name: string; readonly xml: string }[];

/**
 * Paragraph p's first text run's own look, less its revision records and the marks a line writes (and a copied line
 * came out in the style's font); null with none.
 */
function textLook(n: Named, p: number): Look | null {
  const run = firstRun(n, p);
  if (run < 0) return null;
  const rPr = child(n, run, "w:rPr");
  return (rPr < 0 ? [] : children(n, rPr))
    .filter((c) => !MARK_REVISIONS.has(n.name[c] ?? "") && !NOT_COPIED_LOOK.has(n.name[c] ?? ""))
    .filter((c) => n.name[c] !== "w:rPrChange")
    .map((c) => item(n, c));
}

/** The marks a line writes, as a run has them. */
const MARKS = new Set(["w:b", "w:bCs", "w:i", "w:iCs", "w:u", "w:strike", "w:dstrike", "w:vertAlign"]);
const BY_HAND = ["w:rFonts", "w:color", "w:sz", "w:szCs"];
const IN_LINE = new Set(["w:ins", "w:moveTo", "w:smartTag"]);

/** The font, colour and size that most words of paragraph p have by hand, those of its links aside; null with none. */
function wordsLook(n: Named, p: number): Look | null {
  const held = new Map<string, { letters: number; readonly look: Look }>();
  const walk = (el: number): void => {
    for (const c of children(n, el)) {
      if (IN_LINE.has(n.name[c] ?? "")) walk(c);
      const letters = runText(n, c)?.trim().length ?? 0;
      if (letters === 0) continue;
      const rPr = child(n, c, "w:rPr");
      const look = rPr < 0 ? [] : BY_HAND.map((name) => child(n, rPr, name)).filter((x) => x >= 0).map((x) => item(n, x));
      const key = look.map((x) => x.xml).join("");
      held.set(key, { letters: (held.get(key)?.letters ?? 0) + letters, look });
    }
  };
  walk(p);
  return [...held.values()].sort((a, b) => b.letters - a.letters)[0]?.look ?? null;
}

const item = (n: Named, el: number): Look[number] => ({ name: n.name[el] ?? "", xml: source(n, el) });

function source(n: Named, el: number): string {
  const r = elementRange(n.t, el);
  return n.t.source.slice(r.from, r.to);
}

/** The paragraph properties a new paragraph copies from `like`, and its mark's run properties, as markup. */
function copiedProps(n: Named, like: ParagraphLike, w: W): Copied {
  if (like !== null && typeof like === "object") {
    const style = like.style;
    const pStyle =
      style === null ? "" : `<${w.el("pStyle")} ${w.el("val")}="${escapeAttribute(style)}"/>`;
    const look = like.look;
    const run = look?.run ?? [];
    return { pPr: `${pStyle}${look?.pPr ?? ""}`, mark: run.map((x) => x.xml).join(""), run, under: run };
  }
  if (like === null) return { pPr: "", mark: "", run: [], under: [] };
  const pPr = child(n, like, "w:pPr");
  const kept = pPr < 0 ? [] : children(n, pPr).filter((c) => !NOT_COPIED.has(n.name[c] ?? ""));
  const rPr = pPr < 0 ? -1 : child(n, pPr, "w:rPr");
  const mark = rPr < 0 ? [] : children(n, rPr).filter((c) => !MARK_REVISIONS.has(n.name[c] ?? ""));
  const marked = mark.map((c) => item(n, c));
  // A list item's sibling, which may be of another kind, takes the face of its words alone; a copied line all of theirs.
  const listed = pPr >= 0 && child(n, pPr, "w:numPr") >= 0;
  const words = listed ? wordsLook(n, like) : textLook(n, like);
  const rest = listed ? marked.filter((x) => !BY_HAND.includes(x.name)) : [];
  const run = words === null ? marked : [...rest, ...words];
  return {
    pPr: kept.map((c) => source(n, c)).join(""),
    mark: marked.map((x) => x.xml).join(""),
    run,
    under: [...run, ...marked.filter((x) => MARKS.has(x.name) && !run.includes(x))],
  };
}

/** A new paragraph's text as the pieces the agent marked: what each sets on the mark's properties, null for none. */
export type MarkedPieces = readonly { readonly text: string; readonly format: RunFormat | null }[];
/**
 * How a new paragraph's runs are written: its marked pieces, or the runs of the paragraph it copies, moved: "own", or
 * "marked", with the bookmarks and comments on them.
 */
export type NewRuns = MarkedPieces | "own" | "marked";

/**
 * What Reject gives back of `end`, the last paragraph of a container: its properties and its mark's, less a change the
 * author's own turns made of them, which Reject takes back too.
 */
function beforeOwn(n: Named, end: number, w: W, stamp: TurnStamp): Copied {
  const now = copiedProps(n, end, w);
  const pPr = child(n, end, "w:pPr");
  const rPr = pPr < 0 ? -1 : child(n, pPr, "w:rPr");
  return {
    ...now,
    pPr: (pPr < 0 ? null : earlier(n, pPr, stamp)) ?? now.pPr,
    mark: (rPr < 0 ? null : earlier(n, rPr, stamp)) ?? now.mark,
  };
}

/**
 * The properties of a new last paragraph, which holds the old last paragraph's mark: `now`, with a w:rPrChange and a
 * w:pPrChange that record the old mark's where they differ, so Reject gives the old paragraph back.
 */
function endProps(w: W, old: Copied, now: Copied, ids: RevisionIds, stamp: TurnStamp): string {
  const held = (props: string, inner: string): string =>
    inner === "" ? `<${w.el(props)}/>` : `<${w.el(props)}>${inner}</${w.el(props)}>`;
  const recorded = (change: string, props: string, inner: string): string =>
    `<${w.el(change)}${w.revision(ids.next(), stamp)}>${held(props, inner)}</${w.el(change)}>`;
  const mark = `${now.mark}${now.mark === old.mark ? "" : recorded("rPrChange", "rPr", old.mark)}`;
  const pPrChange = now.pPr === old.pPr ? "" : recorded("pPrChange", "pPr", old.pPr);
  return `${now.pPr}${mark === "" ? "" : `<${w.el("rPr")}>${mark}</${w.el("rPr")}>`}${pPrChange}`;
}

/**
 * The looks a new paragraph's tabs take from `like`: a copied paragraph's own tabs', as a style's usual look gives its
 * tab's.
 */
const tabLooksOf = (n: Named, like: ParagraphLike): readonly Look[] | undefined =>
  typeof like === "number"
    ? tabRunLooks(n, like)
    : like?.look?.tab === undefined
      ? undefined
      : [like.look.tab];

/**
 * A new paragraph's runs of some words: one run, or with `tabs` (the like line's tabs' own looks, ops/usual.ts tabLook
 * and tabRunLooks) each tab in a run of the next look, the last for any more, with the piece's format on it, as a
 * write-on line's underlined blank.
 */
function runsWith(
  w: W,
  tabs: readonly Look[] | undefined,
): (rPr: string, words: string, format: RunFormat | null) => string {
  const one = (rPr: string, words: string): string =>
    `<${w.el("r")}>${rPr}${runContent(w, words)}</${w.el("r")}>`;
  if (tabs === undefined || tabs.length === 0) return one;
  let next = 0;
  const tabPr = (format: RunFormat | null): string => {
    const inner = withFormat(w, tabs[Math.min(next++, tabs.length - 1)] ?? [], format ?? {});
    return inner === "" ? "" : `<${w.el("rPr")}>${inner}</${w.el("rPr")}>`;
  };
  return (rPr, words, format) =>
    words
      .split(/(⇥)/u)
      .filter((s) => s !== "")
      .map((s) => one(s === "⇥" ? tabPr(format) : rPr, s))
      .join("");
}

/**
 * New paragraphs placed beside element `at`, each taking the paragraph properties of `like` (a w:p, a style alone, or
 * null for none) and the run properties of its mark, as tracked insertions; a piece of `marked` takes them with its
 * format applied, and one whose `marked` is "own" is `like` moved, its words in its own runs (own-runs.ts). With
 * `endOf` (the last w:p of a container, which the new paragraphs follow), the last new paragraph keeps that
 * paragraph's mark unmarked, with its own properties recorded (endProps), and the writer marks the old paragraph's
 * mark inserted instead: Word cannot reject an inserted mark that ends a cell or a story, so a new last paragraph is
 * written as the old one split. A paragraph's `copies` are fields its text names by their tokens
 * (ops/field-copy.ts). `moves`: the name of the move a paragraph is the new place of (moves.ts). `markups`: a
 * paragraph's runs, written already.
 */
export function newParagraphs(
  n: Named,
  at: number,
  likes: readonly ParagraphLike[],
  texts: readonly string[],
  ids: RevisionIds,
  stamp: TurnStamp,
  endOf: number | null = null,
  marked: readonly (NewRuns | undefined)[] = [],
  copies: readonly (ReadonlyMap<string, FieldCopy> | undefined)[] = [],
  moves: readonly (string | undefined)[] = [],
  markups: readonly (string | undefined)[] = [],
): string {
  const w = wAt(n.t, at);
  return texts
    .map((text, k) => {
      const like = likes[k] ?? null;
      const move = moves[k];
      const tag = move === undefined ? "ins" : "moveTo";
      const runOf = runsWith(w, tabLooksOf(n, like));
      const props = copiedProps(n, like, w);
      const markProps = (): string => {
        const inner = `${markRevision(w, tag, ids, stamp)}${props.mark}`;
        return `${props.pPr}<${w.el("rPr")}>${inner}</${w.el("rPr")}>`;
      };
      const ends = endOf !== null && k === texts.length - 1;
      const pPrInner = ends
        ? endProps(w, beforeOwn(n, endOf, w, stamp), props, ids, stamp)
        : markProps();
      const pPr = pPrInner === "" ? "" : `<${w.el("pPr")}>${pPrInner}</${w.el("pPr")}>`;
      const plain = withFormat(w, props.run, {});
      const rPr = plain === "" ? "" : `<${w.el("rPr")}>${plain}</${w.el("rPr")}>`;
      const cleared = typeof like === "number" ? props.run.filter((x) => KEPT_OF_RUN.has(x.name)) : [];
      const markup = markups[k];
      const mine = marked[k] ?? (markup === undefined ? [{ text, format: null }] : []);
      const changed = (words: string): string =>
        `${openRevision(w, tag, ids, stamp)}${words}${closeRevision(w, tag)}`;
      const own = typeof mine === "string";
      const moved =
        own && typeof like === "number" ? newPictureIds(ownRuns(n, like, changed, mine === "marked"), ids) : null;
      const runs = (own ? [] : mine).map((piece) => {
        const write = (props: string): string =>
          withCopies(
            piece.text,
            copies[k],
            (words) => runOf(props, words, piece.format),
            insertedControl(w, ids, stamp),
          );
        if (piece.format === null) return write(rPr);
        const inner = withFormat(w, piece.format.clear === true ? cleared : props.under, piece.format);
        return write(inner === "" ? "" : `<${w.el("rPr")}>${inner}</${w.el("rPr")}>`);
      });
      const run = text === "" && markup === undefined ? "" : (moved ?? changed(markup ?? runs.join("")));
      const range = move === undefined ? 0 : ids.unrecorded();
      const edge = (e: "Start" | "End"): string =>
        move === undefined ? "" : moveRange(w, "To", e, range, move, stamp);
      const close = `</${w.el("p")}>`;
      // The last paragraph of its container keeps the mark that stood there, so the range ends before it, not after.
      const end = ends ? `${edge("End")}${close}` : `${close}${edge("End")}`;
      return `<${w.el("p")}>${pPr}${edge("Start")}${run}${end}`;
    })
    .join("");
}

/** Markup copied from the file, each drawing in it under an id of its own: the one it is copied from has its. */
export const newPictureIds = (xml: string, ids: RevisionIds): string =>
  xml.replace(/(<(?:[\w.-]+:)?docPr\b[^>]*?\sid=)(["'])[^"']*\2/gu, (_, open: string, q: string) => `${open}${q}${ids.unrecorded()}${q}`);

/** True when paragraph p ends its container: no w:p follows it there. */
export function endsContainer(n: Named, p: number): boolean {
  return !children(n, n.t.parent[p] ?? -1).some((c) => c > p && n.name[c] === "w:p");
}

/** The properties a new paragraph would copy from p, as markup: equal for two paragraphs that would give the same. */
export function propsOf(n: Named, p: ParagraphLike): string {
  const props = copiedProps(n, p, wAt(n.t, typeof p === "number" ? p : n.t.root));
  return `${props.pPr}|${props.mark}`;
}

/** The splice that marks paragraph `p`'s mark inserted, deleted or both, creating its pPr and rPr where it has none. */
export function markSplice(
  n: Named,
  p: number,
  tags: readonly RevisionTag[],
  ids: RevisionIds,
  stamp: TurnStamp,
): XmlSplice {
  const w = wAt(n.t, p);
  return intoMark(n, p, tags.map((tag) => markRevision(w, tag, ids, stamp)).join(""));
}

/**
 * The splice that puts `mark` in the run properties of paragraph `p`'s mark, after a w:ins they hold, creating its pPr
 * and rPr where it has none.
 */
export function intoMark(n: Named, p: number, mark: string): XmlSplice {
  const t = n.t;
  const w = wAt(t, p);
  const rPrWith = `<${w.el("rPr")}>${mark}</${w.el("rPr")}>`;
  const pPrWith = `<${w.el("pPr")}>${rPrWith}</${w.el("pPr")}>`;
  const replace = (el: number, open: string, inner: string, close: string): XmlSplice => {
    const r = elementRange(t, el);
    return { from: r.from, to: r.to, text: `${open}${inner}${close}` };
  };
  const opened = (el: number): string => {
    const tag = tokenText(t, el);
    return `${tag.slice(0, tag.length - 2).trimEnd()}>`;
  };
  if (t.kind[p] === TOKEN.empty) return replace(p, opened(p), pPrWith, `</${w.el("p")}>`);
  const pPr = child(n, p, "w:pPr");
  const after = (offset: number, text: string): XmlSplice => ({ from: offset, to: offset, text });
  if (pPr < 0) return after(t.start[p + 1] ?? 0, pPrWith);
  if (t.kind[pPr] === TOKEN.empty) return replace(pPr, opened(pPr), rPrWith, `</${w.el("pPr")}>`);
  const rPr = child(n, pPr, "w:rPr");
  if (rPr < 0) {
    const tail = children(n, pPr).find(
      (c) => n.name[c] === "w:sectPr" || n.name[c] === "w:pPrChange",
    );
    return after(t.start[tail ?? t.pair[pPr] ?? pPr] ?? 0, rPrWith);
  }
  if (t.kind[rPr] === TOKEN.empty) return replace(rPr, opened(rPr), mark, `</${w.el("rPr")}>`);
  // CT_ParaRPr orders a mark's revisions ins, del, moveFrom, moveTo.
  const ins = child(n, rPr, "w:ins");
  return after(ins >= 0 ? elementRange(t, ins).to : (t.start[rPr + 1] ?? 0), mark);
}

/**
 * A batch's splices with paragraph `p`'s mark marked, first at its offset (markSplice). A `<w:p/>` the batch also fills
 * is replaced whole by its filling, so the mark goes inside that splice: a second splice over the tag would overlap it.
 */
export function withMark(
  n: Named,
  p: number,
  tags: readonly RevisionTag[],
  ids: RevisionIds,
  stamp: TurnStamp,
  splices: readonly XmlSplice[],
): XmlSplice[] {
  const range = elementRange(n.t, p);
  const k =
    n.t.kind[p] === TOKEN.empty
      ? splices.findIndex((s) => s.from === range.from && s.to === range.to)
      : -1;
  const filled = splices[k];
  if (filled === undefined) return [markSplice(n, p, tags, ids, stamp), ...splices];
  // Its filling writes runs only: a format of the same paragraph is refused in a batch that inserts after it.
  const w = wAt(n.t, p);
  const mark = tags.map((tag) => markRevision(w, tag, ids, stamp)).join("");
  const pPr = `<${w.el("pPr")}><${w.el("rPr")}>${mark}</${w.el("rPr")}></${w.el("pPr")}>`;
  const tag = tokenText(n.t, p);
  const open = `${tag.slice(0, tag.length - 2).trimEnd()}>`;
  const text = `${open}${pPr}${filled.text.slice(open.length)}`;
  return splices.map((s, i) => (i === k ? { ...s, text } : s));
}

function removed(n: Named, el: number, stop: number): boolean {
  for (let a = n.t.parent[el] ?? -1; a !== -1 && a !== stop; a = n.t.parent[a] ?? -1)
    if (REMOVING.has(n.name[a] ?? "") || n.name[a] === "w:r") return true;
  return false;
}

/** One run deleted: inside a w:del, with its w:t and w:instrText renamed as deleted text. */
export function deletedRun(n: Named, run: number, ids: RevisionIds, stamp: TurnStamp): string {
  const t = n.t;
  const w = wAt(t, run);
  const range = elementRange(t, run);
  const renames: XmlSplice[] = [];
  for (const c of children(n, run)) {
    const to =
      n.name[c] === "w:t" ? "delText" : n.name[c] === "w:instrText" ? "delInstrText" : null;
    if (to === null) continue;
    const tags = t.kind[c] === TOKEN.start ? [c, t.pair[c] ?? c] : [c];
    for (const tag of tags) {
      const from = (t.start[tag] ?? 0) + (tag === c ? 1 : 2) - range.from;
      renames.push({ from, to: (t.nameEnd[tag] ?? 0) - range.from, text: w.el(to) });
    }
  }
  const body = spliceXml(t.source.slice(range.from, range.to), renames);
  return `${openRevision(w, "del", ids, stamp)}${body}${closeRevision(w, "del")}`;
}

/** The splices that delete every run paragraph `p` shows, as a tracked change; its mark is the caller's (markSplice). */
export function deletedRuns(n: Named, p: number, ids: RevisionIds, stamp: TurnStamp): XmlSplice[] {
  const t = n.t;
  const out: XmlSplice[] = [];
  const end = t.pair[p] ?? p;
  for (let i = p + 1; i < end; i++) {
    if (n.name[i] !== "w:r" || t.kind[i] !== TOKEN.start || removed(n, i, p)) continue;
    const range = elementRange(t, i);
    out.push({ from: range.from, to: range.to, text: deletedRun(n, i, ids, stamp) });
  }
  return out;
}

const TRACKED = new Set(["w:ins", "w:del", "w:moveFrom", "w:moveTo", "w:r"]);

/** The splices that mark every run of paragraph `p` that no revision holds yet inserted; its mark is the caller's. */
export function insertedRuns(n: Named, p: number, ids: RevisionIds, stamp: TurnStamp): XmlSplice[] {
  const t = n.t;
  const w = wAt(t, p);
  const out: XmlSplice[] = [];
  for (let i = p + 1; i < (t.pair[p] ?? p); i++) {
    if (n.name[i] !== "w:r" || t.kind[i] !== TOKEN.start) continue;
    let a = t.parent[i] ?? -1;
    while (a !== -1 && a !== p && !TRACKED.has(n.name[a] ?? "")) a = t.parent[a] ?? -1;
    if (a !== p) continue;
    const range = elementRange(t, i);
    const run = t.source.slice(range.from, range.to);
    out.push({
      ...range,
      text: `${openRevision(w, "ins", ids, stamp)}${run}${closeRevision(w, "ins")}`,
    });
  }
  return out;
}
