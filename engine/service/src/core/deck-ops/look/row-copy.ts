// A copy a row op adds (place-row.ts): the copied piece's element with a new p:cNvPr id, its own a:off and a:ext, and,
// for the row's own copies, one paragraph of the new text in the look of the copied piece's first paragraph. A copy
// whose name was its text takes the new text as its name. It is made and declared at its box, written after the
// copied piece, and its anchor follows the copied piece's, or the copy before it.
import type { RefusalReason } from "@agentic-office/contracts";
import type { AnchorId, MarkSpan, OpId } from "@agentic-office/types";
import { written } from "../../deck-write/marks.ts";
import { newParagraph } from "../../deck-write/newpara.ts";
import { levelOf, paraText, readPara, writePara } from "../../deck-write/para.ts";
import { markupIn } from "../../ops/text.ts";
import type { PieceModel } from "../../pml/index.ts";
import { elementRange } from "../../xml/access.ts";
import { spliceXml, type XmlSplice } from "../../xml/patch.ts";
import type { XmlTokens } from "../../xml/tokenize.ts";
import { forward, type Placed } from "./frame.ts";
import type { Item } from "./place.ts";
import type { LookWork } from "./work.ts";
import { pieceSplices } from "./write-pieces.ts";

export interface NewText {
  readonly text: string;
  readonly marks: readonly MarkSpan[];
}

export interface Copy {
  readonly of: Item;
  /** The row's new text; null for a copy of a piece drawn against the row, which keeps its own. */
  readonly text: NewText | null;
  placed: Placed;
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

/** Each text of `add` as written text, or the refusal its markup earns. */
export function newTexts(add: readonly string[], index: number): NewText[] | RefusalReason {
  const out: NewText[] = [];
  for (const [j, text] of add.entries()) {
    const path = `ops[${index}].row.add[${j}]`;
    const markup = markupIn(text, index, path, true, "");
    if (markup !== null) return markup;
    const nw = written(text, path, null);
    if (!nw.ok) return nw.reason;
    out.push({ text: nw.value.text, marks: nw.value.marks });
  }
  return out;
}

/** The copied body's paragraphs replaced by one of the new text, in the look of its first. */
function textSplice(w: LookWork, t: XmlTokens, c: Copy): XmlSplice[] {
  const paras = c.of.u.piece.text?.paragraphs ?? [];
  const first = paras[0];
  const last = paras.at(-1);
  if (c.text === null || first === undefined || last === undefined) return [];
  const like = readPara(t, first.src.token);
  const src = { kind: "like", para: like } as const;
  const para = newParagraph(w.d, like.pfx, c.text.text, c.text.marks, levelOf(like), src);
  const from = elementRange(t, first.src.token).from;
  return [{ from, to: elementRange(t, last.src.token).to, text: writePara(para) }];
}

function copyXml(w: LookWork, t: XmlTokens, c: Copy, id: number): string {
  const { slide, piece } = c.of.u;
  const own = c.placed.own;
  const first = piece.text?.paragraphs[0];
  const was = first === undefined ? null : paraText(readPara(t, first.src.token));
  const renamed = c.text !== null && was !== null && piece.name === was;
  const edit = {
    slide,
    piece,
    xfrm: { x: own.x, y: own.y, cx: own.cx, cy: own.cy },
    id,
    ...(renamed && c.text !== null ? { name: c.text.text } : {}),
  };
  const r = elementRange(t, piece.src.token);
  const inner = [...pieceSplices(t, edit), ...textSplice(w, t, c)].map((s) => ({
    ...s,
    from: s.from - r.from,
    to: s.to - r.from,
  }));
  return spliceXml(t.source.slice(r.from, r.to), inner);
}

/** The copy written and recorded; its anchor, which the next copy of the same piece follows. */
export function addCopy(w: LookWork, c: Copy, op: OpId, to: AnchorId): AnchorId {
  const { slide, piece, kind, anchor: from } = c.of.u;
  const t = w.d.plan.tokens(slide.part);
  const anchor = w.d.mint(op);
  const xml = copyXml(w, t, c, w.d.shapeIds.next(slide.part, t));
  const box = forward(c.placed);
  const text = c.text === null ? null : c.text.text;
  w.added.push({ op, slide, after: piece, xml, anchor, kind, to });
  const label = text ?? piece.name;
  w.d.facts.made.push({ op, anchor, kind, slide: w.slideNumber(slide), label, from });
  w.d.declare({ op, anchor, kind, text, box });
  const what = text === null ? `copy of {${from}}` : `copy of {${from}} holding "${text}"`;
  w.facts.pieces.push({ op, anchor, before: null, after: box, what });
  w.changed(slide, anchor);
  return anchor;
}
