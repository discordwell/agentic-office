// Small decks for core/fit's tests: one slide of shapes written as XML, read back through the package layer and
// core/pml, so a test names the XML it plants and reads what the core computes from it.
import { DEFAULT_LIMITS, openPackage } from "../opc/index.ts";
import { deckBytes } from "../pml/deck.fixture.ts";
import { readDeck, type DeckModel, type SlideModel } from "../pml/index.ts";

export const EMU_PER_IN = 914_400;
export const emu = (inches: number): number => Math.round(inches * EMU_PER_IN);

export function oneSlide(shapes: string): { deck: DeckModel; slide: SlideModel } {
  const opened = openPackage(
    deckBytes({ slides: [{ id: 256, part: 1, shapes }] }),
    DEFAULT_LIMITS,
    ["presentation"],
  );
  if (!opened.ok) throw new Error(opened.refusal.reason);
  const read = readDeck(opened.doc);
  if (!read.ok) throw new Error(read.refusal.reason);
  const slide = read.model.slides[0];
  if (slide === undefined) throw new Error("the fixture has no slide");
  return { deck: read.model, slide };
}

export interface BoxSpec {
  readonly id: number;
  /** x, y, w, h in EMU. */
  readonly at: readonly [number, number, number, number];
  readonly bodyPr?: string;
  /** a:bodyPr's children, as a:prstTxWarp or an autofit element. */
  readonly bodyKids?: string;
  /** a:p elements. */
  readonly paras: string;
  readonly spPr?: string;
  readonly ph?: string;
  /** A shape, not a text box. */
  readonly shape?: boolean;
  readonly xfrmAttrs?: string;
  /** The a:prstGeom element; a rectangle when absent. */
  readonly geom?: string;
}

/** A text box, or a placeholder when ph is given. */
export function box(s: BoxSpec): string {
  const [x, y, w, h] = s.at;
  const nvPr = s.ph === undefined ? "<p:nvPr/>" : `<p:nvPr><p:ph ${s.ph}/></p:nvPr>`;
  const cNv = s.ph === undefined && s.shape !== true ? '<p:cNvSpPr txBox="1"/>' : "<p:cNvSpPr/>";
  return `<p:sp><p:nvSpPr><p:cNvPr id="${s.id}" name="Box ${s.id}"/>${cNv}${nvPr}</p:nvSpPr><p:spPr><a:xfrm${s.xfrmAttrs ?? ""}><a:off x="${x}" y="${y}"/><a:ext cx="${w}" cy="${h}"/></a:xfrm>${s.geom ?? '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>'}${s.spPr ?? "<a:noFill/>"}</p:spPr><p:txBody><a:bodyPr ${s.bodyPr ?? ""}>${s.bodyKids ?? ""}</a:bodyPr><a:lstStyle/>${s.paras}</p:txBody></p:sp>`;
}

/** One paragraph of runs, each [text, a:rPr attributes, a:rPr children]. */
export function para(runs: readonly (readonly [string, string?, string?])[], pPr = ""): string {
  const rs = runs
    .map(
      ([t, attrs = "", kids = ""]) =>
        `<a:r><a:rPr lang="en-US" ${attrs}>${kids}</a:rPr><a:t>${t}</a:t></a:r>`,
    )
    .join("");
  return `<a:p>${pPr === "" ? "" : `<a:pPr ${pPr}/>`}${rs}</a:p>`;
}

export const latin = (face: string): string => `<a:latin typeface="${face}"/>`;
/** Zero insets, so a box's width and height are its text's room. */
export const NO_INSETS = 'lIns="0" tIns="0" rIns="0" bIns="0"';
