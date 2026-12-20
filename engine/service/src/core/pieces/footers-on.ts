// What a new slide of a master shows of its footer and number where no slide of its layout is there to copy: the
// switches of the master's p:hf, or, for a master with none (as decks other tools write often are), what most of the
// master's slides show, so a new slide carries what its siblings carry; with the words of the nearest footer.
import type { DeckModel, HeaderFooter, MasterModel, SlideModel } from "../pml/index.ts";
import { plainText } from "./text.ts";

export function footersOn(deck: DeckModel, master: MasterModel): HeaderFooter | null {
  if (master.hf !== null) return master.hf;
  const slides = deck.slides.filter((s) => s.master === master.part);
  if (slides.length === 0) return null;
  const most = (type: string): boolean =>
    slides.filter((s) => s.pieces.some((p) => p.placeholder?.type === type)).length * 2 > slides.length;
  return { sldNum: most("sldNum"), ftr: most("ftr"), dt: most("dt"), hdr: false };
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
