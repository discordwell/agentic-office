// A copy a row op adds (place-row.ts): the copied piece's element with a new p:cNvPr id, its own a:off and a:ext, and,
// for the row's own copies, the new text's paragraphs, each in the look of the copied piece's in its place, a word it
// keeps in that word's own; a copy of a shape that holds no text gets a text body of it, centred, as PowerPoint writes a
// shape typed into. A copy whose name was its text takes the new text as its name. It is made and declared at its box,
// written after the copied piece, and its anchor follows the copied piece's, or the copy before it.
import type { RefusalReason } from "@agentic-office/contracts";
import type { LinkSpan } from "@agentic-office/contracts/marks";
import type { AnchorId, MarkSpan, OpId } from "@agentic-office/types";
import { linkedNew, PartLinks } from "../../deck-write/links.ts";
import { written } from "../../deck-write/marks.ts";
import { newParagraph } from "../../deck-write/newpara.ts";
import { newEl, withAttr, RPR_ATTRS, PPR_ATTRS } from "../../deck-write/el.ts";
import { emptyPara, levelOf, paraText, readPara, writePara, type Para } from "../../deck-write/para.ts";
import { slideLang } from "../../deck-write/shapes/add.ts";
import { inMainLook, rewordedItems } from "../../deck-write/reworded.ts";
import { prefixFor } from "../../deck-refs/run-rels.ts";
import { markupOf } from "../../deck-write/markup.ts";
import { bodyRun, type PieceModel } from "../../pml/index.ts";
import { A, kid, P } from "../../pml/xml.ts";
import { elementRange } from "../../xml/access.ts";
import { spliceXml, type XmlSplice } from "../../xml/patch.ts";
import type { XmlTokens } from "../../xml/tokenize.ts";
import { forward, type Placed } from "./frame.ts";
import type { Item } from "./place.ts";
import { atShare } from "./row-fit.ts";
import type { Paint } from "./sets.ts";
import type { LookWork } from "./work.ts";
import { pieceSplices } from "./write-pieces.ts";

export interface NewText {
  readonly text: string;
  readonly marks: readonly MarkSpan[];
  readonly links: readonly LinkSpan[];
}

export interface Copy {
  readonly of: Item;
  /** The new paragraphs; null for a copy of a piece drawn against the row, which keeps its own. */
  readonly text: readonly NewText[] | null;
  placed: Placed;
  /** The preset shape the copy is, where it is another than the copied one's. */
  readonly preset?: string;
  /** The fill it is given in place of the copied one's. */
  readonly fill?: Paint | "none";
}

const KINDS: ReadonlySet<string> = new Set(["text", "shape", "picture", "connector"]);

/** Why a piece cannot be copied whole under one new id, or null when it can. */
export function uncopiable(p: PieceModel): string | null {
  if (p.placeholder !== null) return "a placeholder";
  if (!KINDS.has(p.kind)) return `a ${p.kind}`;
  const c = p.connector;
  if (c !== null && (c.start !== null || c.end !== null)) return "a connector joined to pieces";
  return null;
}

/** Each text of `add`, one paragraph or several, as written text, or the refusal its markup earns. */
export function newTexts(
  w: LookWork,
  add: readonly (string | readonly string[])[],
  index: number,
): NewText[][] | RefusalReason {
  const out: NewText[][] = [];
  for (const [j, texts] of add.entries()) {
    const paras: NewText[] = [];
    for (const text of typeof texts === "string" ? [texts] : texts) {
      const path = `ops[${index}].row.add[${j}]`;
      const markup = markupOf(w.d.ctx, text, index, path, true);
      if (markup !== null) return markup;
      const nw = written(w.d, text, path, null);
      if (!nw.ok) return nw.reason;
      paras.push({ ...nw.value, links: nw.value.links ?? [] });
    }
    out.push(paras);
  }
  return out;
}

/** Whether a piece takes a copy's text: it holds text, or it is a shape that can be given a text body. */
export const takesText = (p: PieceModel): boolean =>
  (p.text?.paragraphs.length ?? 0) > 0 || p.kind === "shape" || p.kind === "text";

/** A copy's paragraph with the links of its new words. */
const ledTo = (w: LookWork, c: Copy, para: Para, x: NewText): Para =>
  linkedNew(() => new PartLinks(w.d, c.of.u.slide.part), para, x.links);

/**
 * A text body of the new text for the copy of a shape that has none, after its p:spPr and its p:style (ECMA-376
 * p:sp's order), in the form PowerPoint writes a shape typed into (shapes/xml.ts): centred both ways, in the look its
 * style and the master give text in a shape, the slide's language marked.
 */
function bodySplice(w: LookWork, t: XmlTokens, c: Copy, texts: readonly NewText[]): XmlSplice[] {
  const el = c.of.u.piece.src.token;
  const after = kid(t, el, "style", P) ?? kid(t, el, "spPr", P);
  const [p, a] = [prefixFor(t, P), prefixFor(t, A)];
  if (after === undefined || p === null || a === null) return [];
  const end = withAttr(
    withAttr(newEl(`${a}:endParaRPr`), "lang", slideLang(w.d, c.of.u.slide.part), RPR_ATTRS),
    "dirty",
    "0",
    RPR_ATTRS,
  );
  const like = emptyPara(`${a}:`, withAttr(newEl(`${a}:pPr`), "algn", "ctr", PPR_ATTRS), end);
  const paras = texts.map((x) => {
    const para = newParagraph(w.d, `${a}:`, x.text, x.marks, 1, { kind: "like", para: like });
    return writePara(ledTo(w, c, para, x));
  });
  const at = elementRange(t, after).to;
  const body =
    `<${p}:txBody><${a}:bodyPr wrap="square" rtlCol="0" anchor="ctr"><${a}:noAutofit/></${a}:bodyPr>` +
    `<${a}:lstStyle/>${paras.join("")}</${p}:txBody>`;
  return [{ from: at, to: at, text: body }];
}

/**
 * The copied body's paragraphs replaced by the new ones, each in the look most of the one in its place has, else of
 * its last, the words it keeps in their own.
 */
function textSplice(w: LookWork, t: XmlTokens, c: Copy): XmlSplice[] {
  const paras = c.of.u.piece.text?.paragraphs ?? [];
  const first = paras[0];
  const last = paras.at(-1);
  if (c.text === null) return [];
  if (first === undefined || last === undefined) return bodySplice(w, t, c, c.text);
  const { slide, path } = c.of.u;
  const made = c.text.map((x, j) => {
    const k = Math.min(j, paras.length - 1);
    const like = readPara(t, (paras[k] ?? first).src.token);
    const src = { kind: "like", para: inMainLook(like) } as const;
    const plain = newParagraph(w.d, like.pfx, x.text, x.marks, levelOf(like), src);
    const items = rewordedItems(like, x.text, x.marks);
    const para = ledTo(w, c, items === null ? plain : { ...plain, items }, x);
    return writePara(atShare(para, bodyRun(w.state.deck, slide, { piece: path }, k).sizePt, w.share));
  });
  const from = elementRange(t, first.src.token).from;
  return [{ from, to: elementRange(t, last.src.token).to, text: made.join("") }];
}

function copyXml(w: LookWork, t: XmlTokens, c: Copy, id: number): string {
  const { slide, piece } = c.of.u;
  const own = c.placed.own;
  const first = piece.text?.paragraphs[0];
  const was = first === undefined ? null : paraText(readPara(t, first.src.token));
  const named = c.text?.[0]?.text;
  const renamed = named !== undefined && was !== null && piece.name === was;
  const edit = {
    slide,
    piece,
    xfrm: { x: own.x, y: own.y, cx: own.cx, cy: own.cy },
    id,
    ...(renamed ? { name: named } : {}),
    ...(c.preset === undefined ? {} : { run: { preset: c.preset, adjusts: [] } }),
    ...(c.fill === undefined ? {} : { fill: c.fill }),
  };
  const r = elementRange(t, piece.src.token);
  const inner = [...pieceSplices(t, edit), ...textSplice(w, t, c)].map((s) => ({
    ...s,
    from: s.from - r.from,
    to: s.to - r.from,
  }));
  return spliceXml(t.source.slice(r.from, r.to), inner);
}

/**
 * The copy written after `under` and recorded, its anchor after that one's; its anchor, which the next copy of the
 * same piece follows.
 */
export function addCopy(
  w: LookWork,
  c: Copy,
  op: OpId,
  under: { readonly piece: PieceModel; readonly anchor: AnchorId },
): AnchorId {
  const { slide, piece, kind, anchor: from } = c.of.u;
  const t = w.d.plan.tokens(slide.part);
  const anchor = w.d.mint(op);
  const xml = copyXml(w, t, c, w.d.shapeIds.next(slide.part, t));
  const box = forward(c.placed);
  const text = c.text === null ? null : c.text.map((x) => x.text).join(" / ");
  w.added.push({ op, slide, after: under.piece, xml, anchor, kind, to: { after: under.anchor } });
  const label = text ?? piece.name;
  w.d.facts.made.push({ op, anchor, kind, slide: w.slideNumber(slide), label, from });
  w.d.declare({ op, anchor, kind, text: c.text?.length === 1 ? text : null, box });
  const what = text === null ? `copy of {${from}}` : `copy of {${from}} holding "${text}"`;
  w.facts.pieces.push({ op, anchor, before: null, after: box, what });
  w.changed(slide, anchor);
  return anchor;
}
