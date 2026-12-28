// An AltPlan written: the words in the attribute Word shows as a picture's alt text, descr on its wp:docPr, or alt on an
// older picture's v:shape, and on the picture inside (pic:cNvPr) where that said the same. Direct in either mode: Word
// does not track an alt text. The block's text takes the picture's new token, and the write is a declared construct.
import { altLabel, altOf } from "@agentic-office/contracts/marks";
import { layoutOf, type AtomSeg } from "../ops/layout.ts";
import { atomToken } from "../projection/coverage.ts";
import { shownText } from "../projection/box-words.ts";
import type { Named, WDoc, WPara } from "../wml/index.ts";
import { descendant, vmlShape } from "../wml/objects.ts";
import {
  attributesOf,
  decodeAttribute,
  escapeAttribute,
  type XmlSplice,
} from "../xml/index.ts";
import type { AltPlan, PicturePiece } from "./alt.ts";
import type { ConstructState } from "./host.ts";

/** Attribute `name` of element `el` made `value`, added where it has none; null leaves the element as it is. */
function attributeSplice(n: Named, el: number, name: string, value: string): XmlSplice | null {
  const held = attributesOf(n.t, el).find((a) => a.name === name);
  const text = escapeAttribute(value);
  if (held !== undefined) {
    // The quotes go with the value, which is escaped for these.
    return { from: held.valueStart - 1, to: held.valueEnd + 1, text: `"${text}"` };
  }
  const at = n.t.nameEnd[el];
  return at === undefined || value === "" ? null : { from: at, to: at, text: ` ${name}="${text}"` };
}

const valueOf = (n: Named, el: number, name: string): string => {
  const held = attributesOf(n.t, el).find((a) => a.name === name);
  return held === undefined ? "" : decodeAttribute(held.raw);
};

/** What a picture's elements take for its new alt text. */
function splicesOf(n: Named, { el }: PicturePiece, alt: string): XmlSplice[] {
  const docPr = descendant(n, el, "wp:docPr");
  if (docPr < 0) {
    const shape = vmlShape(n, el);
    return shape < 0 ? [] : [attributeSplice(n, shape, "alt", alt)].filter((s) => s !== null);
  }
  const had = valueOf(n, docPr, "descr");
  const inner = descendant(n, el, "pic:cNvPr");
  const both = inner >= 0 && had !== "" && valueOf(n, inner, "descr") === had;
  // A title stands for a description a picture lacks, so none is left where the alt text is taken off.
  const title = alt === "" && valueOf(n, docPr, "title") !== "";
  return [
    attributeSplice(n, docPr, "descr", alt),
    title ? attributeSplice(n, docPr, "title", "") : null,
    both ? attributeSplice(n, inner, "descr", alt) : null,
  ].filter((s) => s !== null);
}

/** The tokens of a paragraph's pictures in its match text, in reading order. */
export const pictureAtoms = (para: WPara, wdoc: WDoc, n: Named): readonly AtomSeg[] =>
  (layoutOf(para, wdoc, (el) => n.name[el] === "w:t")?.segments ?? []).flatMap((x) => (x.k === "atom" && altOf(x.token) !== null ? [x] : []));

export function writeAlt(s: ConstructState, plan: AltPlan): void {
  const { n, para, picture, target } = plan;
  s.host.part(target.story.story.part).splices.push(...splicesOf(n, picture, plan.alt));
  const token = (alt: string): string => atomToken(`${picture.label}, ${altLabel(alt)}`);
  const [was, now] = [token(picture.alt), token(plan.alt)];
  const seg = para === null ? undefined : pictureAtoms(para, s.host.wdoc, n)[plan.nth - 1];
  s.region(
    target.anchor,
    plan.op,
    shownText(target.block.body),
    seg === undefined ? null : { from: seg.from, to: seg.to, text: now },
  );
  s.declare({ op: plan.op, kind: "control", on: target.anchor, key: "", before: was, after: now });
}
