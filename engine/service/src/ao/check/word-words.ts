// A paragraph's words, each with the look it shows in, so that two versions of a paragraph can be laid side by side.
import { effectiveProps, fieldName, styledProps, type FontRef, type Piece, type RunProps, type StyleSheet } from "../../core/index.ts";
import type { TextPara } from "./word-read.ts";

export interface Look {
  readonly font: string;
  /** In points. */
  readonly size: number;
  readonly bold: boolean;
  readonly italic: boolean;
  readonly underlined: boolean;
  readonly struck: boolean;
  /** Six hex digits, "" for the text's own. */
  readonly colour: string;
  readonly highlight: string;
  /** Whether a figure or a letter of it stands above or below the line, as in m² or H₂O. */
  readonly raised: boolean;
}
export interface Word {
  readonly text: string;
  readonly look: Look;
}

const face = (f: FontRef | undefined): string => (f !== undefined && "face" in f ? f.face : "");
const colourOf = (c: string | undefined): string => (c === undefined || c === "auto" || c === "000000" ? "" : c.toUpperCase());

export const lookOf = (p: RunProps): Look => ({
  font: p.font ?? face(p.fonts?.ascii),
  size: Number(p.sz ?? "20") / 2,
  bold: p.b === true,
  italic: p.i === true,
  underlined: p.u === true,
  struck: p.s === true || p.dstrike === true,
  colour: colourOf(p.color),
  highlight: p.highlight === undefined || p.highlight === "none" ? "" : p.highlight,
  raised: false,
});
export const typeOf = (l: Look): string => `${l.font === "" ? "the default font" : l.font} ${l.size}`;
/** How a paragraph style shows its words. */
export const styleLook = (sheet: StyleSheet, id: string | null): Look => {
  const style = id ?? sheet.defaultParagraph;
  return lookOf(effectiveProps(sheet, style, null, styledProps(sheet, style, null)));
};
/** What a typist raises, and nobody misses: the letters after a day's number, a mark of a trade name. */
const TYPED_RAISED = /^(?:st|nd|rd|th|er|re|e|o|a|tm|sm|r|c|®|©|™)$/iu;
const isRaised = (text: string, p: RunProps): boolean =>
  (p.vert === "sup" || p.vert === "sub") && /[\p{L}\p{N}]/u.test(text) && !TYPED_RAISED.test(text.trim());

/** A link's line and colour say that it is one, and go with it. */
const unlinked = ({ u: _u, color: _c, ...rest }: RunProps): RunProps => rest;

/** Each text of the pieces that the accepted file keeps, with its run's properties. */
export function* textsIn(pieces: readonly Piece[]): Generator<{ readonly text: string; readonly props: RunProps }> {
  for (const p of pieces) {
    // A link's field that the reader keeps as a field is one too.
    const linked = p.k === "link" ? p.children : p.k === "field" && fieldName(p.instr) === "HYPERLINK" ? p.result : null;
    if (linked !== null) for (const x of textsIn(linked)) yield { text: x.text, props: unlinked(x.props) };
    // A prompt that asks for a value is no word of the text, and its grey no look of one.
    else if (p.k === "control") yield* p.props.placeholder ? [] : textsIn(p.children);
    else if (p.k === "field") yield* textsIn(p.result);
    else if (p.k === "text" && !p.revs.some((r) => r.kind === "del" || r.kind === "moveFrom")) yield { text: p.text, props: p.props };
    else if (p.k === "tab" || p.k === "break" || p.k === "object") yield { text: " ", props: p.props };
  }
}

const longer = ({ text, look }: Word, by: string, raised: boolean): Word => ({ text: text + by, look: raised ? { ...look, raised } : look });

const read = new WeakMap<TextPara, readonly Word[]>();
/** Its words, a word over two runs in the look of its first letter. */
export function wordsOf(p: TextPara): readonly Word[] {
  const known = read.get(p);
  if (known !== undefined) return known;
  const out: Word[] = [];
  let open: Word | null = null;
  for (const { text, props } of textsIn(p.para.pieces)) {
    const look = { ...lookOf(props), raised: isRaised(text, props) };
    for (const c of text.split(/(\s+)/u)) {
      if (c === "") continue;
      if (/^\s/u.test(c)) {
        if (open !== null) out.push(open);
        open = null;
      } else if (open === null) open = { text: c, look };
      else open = longer(open, c, look.raised);
    }
  }
  if (open !== null) out.push(open);
  read.set(p, out);
  return out;
}

/** The language its first words are marked as, "en-GB"; "" for none. */
export function tagIn(p: TextPara): string {
  const [first] = textsIn(p.para.pieces);
  return first?.props.lang ?? "";
}

/** The words both lists hold in one order, as pairs of places: a longest common run of words. */
export function keptWords(a: readonly Pick<Word, "text">[], b: readonly Pick<Word, "text">[]): [number, number][] {
  const w = b.length + 1;
  const most = new Uint32Array((a.length + 1) * w);
  const at = (i: number, j: number): number => most[i * w + j] ?? 0;
  for (let i = a.length - 1; i >= 0; i--)
    for (let j = b.length - 1; j >= 0; j--)
      most[i * w + j] = a[i]?.text === b[j]?.text ? at(i + 1, j + 1) + 1 : Math.max(at(i + 1, j), at(i, j + 1));
  const out: [number, number][] = [];
  for (let i = 0, j = 0; i < a.length && j < b.length;) {
    if (a[i]?.text === b[j]?.text) out.push([i++, j++]);
    else if (at(i + 1, j) >= at(i, j + 1)) i++;
    else j++;
  }
  return out;
}
