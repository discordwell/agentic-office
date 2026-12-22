// The deck as ao's drawings hand it to LibreOffice: a copy whose date, footer and slide-number placeholders state on
// each paragraph and run the look they take from their layout and master, as PowerPoint draws them. LibreOffice 26.8
// turns such a placeholder that states nothing into its own footer field: a footer it draws in Liberation Serif 14 pt,
// black and centred, whatever the layout and master say, and a slide number not at all when the layout's placeholder
// holds no number field. One that states any look it draws as a shape of the slide, with its look (measured). The
// file itself is never changed.
import type { ClassLook, OpenDocument } from "@agentic-office/contracts";
import { statePara, stateRun } from "../core/deck-write/class-look.ts";
import { newEl, readEl, writeEl, type El } from "../core/deck-write/el.ts";
import { insertFirst } from "../core/deck-refs/xml-edits.ts";
import { partXml, replaceParts, type PartEdit } from "../core/opc/index.ts";
import {
  effectivePara,
  effectiveRun,
  type DeckModel,
  type EffectiveRun,
  type RunProps,
  type SlideModel,
} from "../core/pml/index.ts";
import { A, kid } from "../core/pml/xml.ts";
import { elementRange, prefixOf, tagName } from "../core/xml/access.ts";
import { spliceXml, type XmlSplice } from "../core/xml/patch.ts";
import type { XmlTokens } from "../core/xml/tokenize.ts";
import { unstatedEdits } from "./deck-unstated.ts";

const FOOTERS: ReadonlySet<string> = new Set(["dt", "ftr", "sldNum"]);

/** What the run's own a:rPr leaves to its layout and master, as the run shows it. */
export const unstated = (own: RunProps, e: EffectiveRun): ClassLook => ({
  ...(own.font === undefined ? { face: { ref: e.fontRef, name: e.face } } : {}),
  ...(own.size === undefined ? { sizePt: e.sizePt } : {}),
  // As drawn: the reference's modifiers are resolved through the slide's colour map.
  ...(own.color === undefined ? { color: { ref: null, rgb: e.color.rgb } } : {}),
  ...(own.bold === undefined ? { bold: e.bold } : {}),
  ...(own.italic === undefined ? { italic: e.italic } : {}),
});

/** Element `parent`'s child `local` rewritten by `edit`, or made by it and put first; `a` is the prefix with its colon. */
function firstKid(
  t: XmlTokens,
  parent: number,
  [a, local]: readonly [string, string],
  edit: (el: El) => El,
): XmlSplice {
  const own = kid(t, parent, local, A);
  if (own === undefined) return insertFirst(t, parent, writeEl(edit(newEl(`${a}${local}`))));
  const r = elementRange(t, own);
  return { from: r.from, to: r.to, text: writeEl(edit(readEl(t, own))) };
}

function pieceSplices(t: XmlTokens, deck: DeckModel, slide: SlideModel, i: number): XmlSplice[] {
  const piece = slide.pieces[i];
  if (piece?.text == null || !FOOTERS.has(piece.placeholder?.type ?? "")) return [];
  const at = { piece: [i] };
  return piece.text.paragraphs.flatMap((p, k) => {
    const pfx = prefixOf(tagName(t, p.src.token));
    const a = pfx === "" ? "" : `${pfx}:`;
    const runs = p.runs.flatMap((r, j) =>
      r.kind === "text" || r.kind === "field"
        ? [{ r, look: unstated(r.props, effectiveRun(deck, slide, at, k, j)) }]
        : [],
    );
    if (runs.length === 0) return [];
    const align = p.props.align === undefined ? effectivePara(deck, slide, at, k).align : null;
    return [
      ...(align === null
        ? []
        : [firstKid(t, p.src.token, [a, "pPr"], (el) => statePara(el, { align }, a))]),
      ...runs
        .filter(({ look }) => Object.keys(look).length > 0)
        .map(({ r, look }) => firstKid(t, r.src.token, [a, "rPr"], (el) => stateRun(el, look, a))),
    ];
  });
}

/**
 * The package with each slide's footer placeholders' look stated, and what deck-unstated.ts states, or `doc` itself
 * when none needs it.
 */
export function drawnDeck(doc: OpenDocument, deck: DeckModel): OpenDocument {
  // The deck's own places are of the file as it was read, so its footers go first.
  const footed = edited(doc, footerEdits(doc, deck));
  return edited(footed, unstatedEdits(footed));
}

function edited(doc: OpenDocument, edits: readonly PartEdit[]): OpenDocument {
  if (edits.length === 0) return doc;
  const r = replaceParts(doc, edits);
  return r.ok ? r.doc : doc;
}

function footerEdits(doc: OpenDocument, deck: DeckModel): PartEdit[] {
  return deck.slides.flatMap((slide) => {
    const read = partXml(doc, slide.part);
    if (read === undefined || !read.ok) return [];
    const t = read.xml.tokens;
    const splices = slide.pieces.flatMap((_, i) => pieceSplices(t, deck, slide, i));
    return splices.length === 0 ? [] : [{ part: slide.part, text: spliceXml(t.source, splices) }];
  });
}
