// Decks for the tests of where words sit against a drawing's ink, from the generator's matrix: a master that
// draws a see-through picture with a band at its foot, and text boxes of one 18 pt line.
import {
  DEFAULT_LIMITS,
  openPackage,
  partXml,
  relationshipsPartOf,
  replaceParts,
  savePackage,
} from "@agentic-office/service/core";
import { readDeck } from "@agentic-office/service/core/pml";
import type { PartName } from "@agentic-office/types";

const EMU = 914_400;
const emu = (inches: number): number => Math.round(inches * EMU);
const IMAGE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image";

function opened(bytes: Uint8Array) {
  const o = openPackage(bytes, DEFAULT_LIMITS, ["presentation"]);
  if (!o.ok) throw new Error(`the deck does not open: ${o.refusal.reason}`);
  const deck = readDeck(o.doc);
  if (!deck.ok) throw new Error(`the deck does not read: ${deck.refusal.reason}`);
  return { doc: o.doc, deck: deck.model };
}

function textOf(doc: Parameters<typeof partXml>[0], part: PartName): string {
  const r = partXml(doc, part);
  if (r === undefined || !r.ok) throw new Error(`${part} is not an XML part`);
  return r.xml.text;
}

/** The deck's first master drawing `png` as a picture behind every slide, in inches at the slide's foot unless told. */
export function masterPictureOn(bytes: Uint8Array, png: Uint8Array, { x, y, w, h }: { readonly x: number; readonly y: number; readonly w: number; readonly h: number } = { x: 0, y: 6.5, w: 13.33, h: 1 }): Uint8Array {
  const { doc, deck } = opened(bytes);
  const master = deck.masters[0]?.part;
  if (master === undefined) throw new Error("the deck has no master");
  const rels = relationshipsPartOf(master);
  const pic = `<p:pic><p:nvPicPr><p:cNvPr id="995" name="Band picture"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr><p:blipFill><a:blip r:embed="rId995"/><a:stretch><a:fillRect/></a:stretch></p:blipFill><p:spPr><a:xfrm><a:off x="${emu(x)}" y="${emu(y)}"/><a:ext cx="${emu(w)}" cy="${emu(h)}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>`;
  const r = replaceParts(doc, [
    { part: "/ppt/media/band-5l.png" as PartName, bytes: png },
    { part: master, text: textOf(doc, master).replace("</p:spTree>", `${pic}</p:spTree>`) },
    {
      part: rels,
      text: textOf(doc, rels).replace(
        "</Relationships>",
        `<Relationship Id="rId995" Type="${IMAGE}" Target="../media/band-5l.png"/></Relationships>`,
      ),
    },
  ]);
  if (!r.ok) throw new Error(`the master picture was not added: ${r.refusal.reason}`);
  return savePackage(r.doc);
}

let id = 960;

/**
 * Slide n with a text box at x, y, 6.00 × 1.00 in, top inset 0.05 in, anchored at its top, `words` in one 18 pt line,
 * single spaced, then `empty` empty paragraphs.
 */
export function wordsBoxOn(
  bytes: Uint8Array,
  n: number,
  at: { readonly x: number; readonly y: number },
  empty = 0,
  words = "Words by the band",
): Uint8Array {
  const { x, y } = at;
  id += 1;
  const { doc, deck } = opened(bytes);
  const part = deck.slides[n - 1]?.part;
  if (part === undefined) throw new Error(`the deck has no slide ${n}`);
  // Single spacing with no space around a paragraph, whatever the deck's own text style says.
  const pPr =
    '<a:pPr marL="0" indent="0"><a:lnSpc><a:spcPct val="100000"/></a:lnSpc><a:spcBef><a:spcPts val="0"/></a:spcBef><a:spcAft><a:spcPts val="0"/></a:spcAft><a:buNone/></a:pPr>';
  const para = (words: string): string =>
    `<a:p>${pPr}<a:r><a:rPr lang="en-US" sz="1800"/><a:t>${words}</a:t></a:r></a:p>`;
  const box = `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="Words ${id}"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="${emu(x)}" y="${emu(y)}"/><a:ext cx="${emu(6)}" cy="${EMU}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr><p:txBody><a:bodyPr wrap="square" lIns="91440" tIns="45720" rIns="91440" bIns="45720" anchor="t"><a:noAutofit/></a:bodyPr><a:lstStyle/>${para(words)}${`<a:p>${pPr}<a:endParaRPr lang="en-US" sz="1800"/></a:p>`.repeat(empty)}</p:txBody></p:sp>`;
  const r = replaceParts(doc, [
    { part, text: textOf(doc, part).replace("</p:spTree>", `${box}</p:spTree>`) },
  ]);
  if (!r.ok) throw new Error(`the text box was not added: ${r.refusal.reason}`);
  return savePackage(r.doc);
}
