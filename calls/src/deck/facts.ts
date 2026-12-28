// What is known of a deck as a whole.
import type { FiledLayout } from "@agentic-office/deck/laid-out";
import { holdsMacros, isSigned } from "../kept.ts";
import type { DeckFacts } from "./types.ts";

const EMU_IN_POINT = 12_700;

export function factsOf({ base, shown, filed: { deck, doc } }: FiledLayout, masters: DeckFacts["masters"]): DeckFacts {
  const { header } = shown;
  const { title, author, language } = header.properties ?? { title: null, author: null, language: null };
  return {
    size: { width: deck.size.cx / EMU_IN_POINT, height: deck.size.cy / EMU_IN_POINT },
    title,
    author,
    language,
    slides: shown.slides.map((s, i) => {
      const model = deck.slides[i];
      return {
        line: s.anchor,
        slide: s.number,
        slideId: model?.key ?? 0,
        title: base.slides[i]?.title ?? null,
        layout: s.layout,
        section: s.section,
        hidden: s.hidden,
        transition: s.transition,
        animated: (model?.timing?.effects.length ?? 0) + (model?.timing?.builds.length ?? 0) > 0,
      };
    }),
    layouts: header.layouts.map((l) => ({ name: l.name, places: l.placeholders, slides: l.slides })),
    masters,
    themes: header.themes.map((t) => ({
      name: t.name,
      headingFont: t.heading.name,
      bodyFont: t.body.name,
      colours: Object.fromEntries(t.colors.map((c) => [c.slot, c.rgb])),
    })),
    sections: header.sections,
    signed: isSigned(doc),
    macros: holdsMacros(doc),
  };
}
