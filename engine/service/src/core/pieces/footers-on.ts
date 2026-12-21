// What a new slide of a master shows of its footer and number where no slide of its layout is there to copy: the
// switches of the master's p:hf, or, for a master with none (as decks other tools write often are), what most of the
// master's slides show, so a new slide carries what its siblings carry; with the words of the nearest footer. And
// which layouts are a title slide's, which a deck-wide footer or slide number leaves out unless asked.
import type {
  DeckModel,
  HeaderFooter,
  LayoutModel,
  MasterModel,
  SlideModel,
} from "../pml/index.ts";
import { plainText } from "./text.ts";

/** Whether the slide shows a placeholder of `type`: its footer or its number. */
export const showsPlace = (s: SlideModel, type: "ftr" | "sldNum" | "dt"): boolean =>
  s.pieces.some((p) => p.placeholder?.type === type);

export function footersOn(deck: DeckModel, master: MasterModel): HeaderFooter | null {
  if (master.hf !== null) return master.hf;
  const slides = deck.slides.filter((s) => s.master === master.part);
  if (slides.length === 0) return null;
  const most = (type: "ftr" | "sldNum" | "dt"): boolean =>
    slides.filter((s) => showsPlace(s, type)).length * 2 > slides.length;
  return { sldNum: most("sldNum"), ftr: most("ftr"), dt: most("dt"), hdr: false };
}

/**
 * A title slide's layout: one of type title or with a centred title's place, or one whose text places are a title and
 * a subtitle alone, as a template's own cover is, which often carries no type.
 */
export function isTitleLayout(l: LayoutModel): boolean {
  const types = new Set(l.placeholders.map((p) => p.type));
  if (l.type === "title" || types.has("ctrTitle")) return true;
  const alone = !types.has("body") && !types.has("obj") && l.type !== "secHead";
  return types.has("title") && types.has("subTitle") && alone;
}

/** The words of the footer on the first of `slides` that has one with words, or null. */
export function footerWords(slides: readonly SlideModel[]): string | null {
  for (const s of slides)
    for (const p of s.pieces) {
      if (p.placeholder?.type !== "ftr") continue;
      const words = (p.text?.paragraphs ?? []).map(plainText).join(" ").trim();
      if (words !== "") return words;
    }
  return null;
}
