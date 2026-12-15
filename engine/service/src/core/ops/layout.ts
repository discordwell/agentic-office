// A paragraph's match text laid over its markup: which element shows each character. It walks the pieces by the
// rules of projection/present.ts, and the writer refuses a block whose layout text is not the projection's, so
// the two cannot drift without a write noticing.
import { removes } from "../revisions/read/shape.ts";
import { atomToken, levelOf, quote } from "../projection/coverage.ts";
import { present } from "../projection/present.ts";
import type { Piece, Revision, WDoc, WPara } from "../wml/index.ts";

type Leaf = Extract<Piece, { k: "text" | "tab" | "break" | "object" }>;

/** Text the writer may cut: the characters of one w:t. */
export interface TextSeg {
  readonly k: "text";
  readonly from: number;
  readonly to: number;
  readonly text: string;
  readonly leaf: Leaf;
}
/** One shown character from one element kept whole: a tab, a line break, a non-breaking or soft hyphen. */
export interface CharSeg {
  readonly k: "char";
  readonly from: number;
  readonly to: number;
  readonly leaf: Leaf;
}
/** One ⟦…⟧ token, shown by the elements from `first` through `last` (token indexes). Never cut, never written. */
export interface AtomSeg {
  readonly k: "atom";
  readonly from: number;
  readonly to: number;
  readonly token: string;
  readonly first: number;
  readonly last: number;
  readonly revs: readonly Revision[];
}
/** Text a pending deletion or move removes: it shows nothing, and sits at `from`. */
export interface GoneSeg {
  readonly k: "gone";
  readonly from: number;
  readonly to: number;
  readonly revs: readonly Revision[];
  readonly el: number;
  /** What it would show, in match text; null for a field, a control or an object. */
  readonly text: string | null;
  /** The deleted text, tab or line break it is; none for a field, a control or an object. */
  readonly leaf?: Leaf;
}
export type Segment = TextSeg | CharSeg | AtomSeg | GoneSeg;

export interface Layout {
  readonly text: string;
  readonly segments: readonly Segment[];
}

class Layouter {
  readonly segments: Segment[] = [];
  private pos = 0;
  private hidden: { text: string; first: number; last: number; revs: readonly Revision[] } | null =
    null;
  private readonly wdoc: WDoc;
  private readonly isText: (el: number) => boolean;

  constructor(wdoc: WDoc, isText: (el: number) => boolean) {
    this.wdoc = wdoc;
    this.isText = isText;
  }

  private push(s: Segment): void {
    this.segments.push(s);
    this.pos = s.to;
  }

  flushHidden(): void {
    const h = this.hidden;
    if (h === null) return;
    this.hidden = null;
    const token = atomToken(`hidden text: ${quote(h.text)}`);
    this.push({
      k: "atom",
      from: this.pos,
      to: this.pos + token.length,
      token,
      first: h.first,
      last: h.last,
      revs: h.revs,
    });
  }

  private atom(token: string, first: number, last: number, revs: readonly Revision[]): void {
    this.flushHidden();
    this.push({ k: "atom", from: this.pos, to: this.pos + token.length, token, first, last, revs });
  }

  pieces(pieces: readonly Piece[]): void {
    for (const p of pieces) this.piece(p);
  }

  private piece(p: Piece): void {
    switch (p.k) {
      case "mark":
        return;
      case "field": {
        if (removes(p.revs)) {
          this.gone(p.revs, p.at, null);
          return;
        }
        if (levelOf(p.construct) !== "atom") this.pieces(p.result);
        else this.atom(present([p], this.wdoc).text, p.at, p.end < 0 ? p.at : p.end, p.revs);
        return;
      }
      case "link":
        if (levelOf("hyperlink") !== "text") {
          this.atom(present([p], this.wdoc).text, p.at, p.at, []);
          return;
        }
        this.flushHidden();
        this.pieces(p.children);
        this.flushHidden();
        return;
      case "control":
        if (removes(p.revs)) {
          this.gone(p.revs, p.at, null);
          return;
        }
        if (levelOf("control.inline") !== "atom") this.pieces(p.children);
        else this.atom(present([p], this.wdoc).text, p.at, p.at, []);
        return;
      case "text":
      case "tab":
      case "break":
      case "object":
        this.leaf(p);
    }
  }

  private gone(revs: readonly Revision[], el: number, text: string | null, leaf?: Leaf): void {
    const seg: GoneSeg = { k: "gone", from: this.pos, to: this.pos, revs, el, text };
    this.segments.push(leaf === undefined ? seg : { ...seg, leaf });
  }

  private leaf(p: Leaf): void {
    if (removes(p.revs)) {
      const text = p.k === "text" ? p.text : p.k === "tab" ? "⇥" : p.k === "break" ? "↵" : null;
      this.gone(p.revs, p.el, text, text === null ? undefined : p);
      return;
    }
    if (p.k === "object") {
      const level = levelOf(p.construct);
      if (level === "atom" || level === "text")
        this.atom(present([p], this.wdoc).text, p.run, p.run, p.revs);
      return;
    }
    if (p.props.vanish === true && levelOf("run.hidden") === "atom") {
      const add = p.k === "text" ? p.text : " ";
      if (this.hidden === null)
        this.hidden = { text: add, first: p.run, last: p.run, revs: p.revs };
      else this.hidden = { ...this.hidden, text: this.hidden.text + add, last: p.run };
      return;
    }
    this.flushHidden();
    if (p.k === "text" && this.isText(p.el))
      this.push({ k: "text", from: this.pos, to: this.pos + p.text.length, text: p.text, leaf: p });
    else {
      const width = p.k === "text" ? p.text.length : 1;
      this.push({ k: "char", from: this.pos, to: this.pos + width, leaf: p });
    }
  }
}

/** What a segment shows: its own characters, as the projection writes them. */
function shownBy(s: Exclude<Segment, GoneSeg>): string {
  if (s.k === "text") return s.text;
  if (s.k === "atom") return s.token;
  if (s.leaf.k === "tab") return "⇥";
  if (s.leaf.k === "break") return "↵";
  return s.leaf.k === "text" ? s.leaf.text : "";
}

/**
 * The layout of a paragraph, or null when its text differs from what the projection shows: then the writer would
 * place an edit by a map that is not the agent's, and it writes nothing.
 */
export function layoutOf(para: WPara, wdoc: WDoc, isText: (el: number) => boolean): Layout | null {
  const l = new Layouter(wdoc, isText);
  l.pieces(para.pieces);
  l.flushHidden();
  const shown = present(para.pieces, wdoc).text;
  let at = 0;
  for (const s of l.segments) {
    if (s.k === "gone") continue;
    if (s.from !== at || shown.slice(s.from, s.to) !== shownBy(s)) return null;
    at = s.to;
  }
  return at === shown.length ? { text: shown, segments: l.segments } : null;
}
