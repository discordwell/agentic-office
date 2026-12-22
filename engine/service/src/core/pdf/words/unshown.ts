// The words of a page that some readers draw and others leave blank, or none draws: letters of an embedded font whose
// numbers the font's own list gives other glyphs, or none (core/pdf/face/agree.ts). The page's drawing shows them all
// the same, as the engine that draws it is one of the readers that find them.
import type { ObjRef } from "@agentic-office/types";
import { walkContent, type Show } from "../content/walk.ts";
import { agreedOn, type Agreed, type Fault } from "../face/index.ts";
import type { DrawFont } from "../fill/fonts.ts";
import { refOf, type ObjectDoc } from "../objects/index.ts";
import type { PageNode } from "../read/index.ts";
import { contentStreams } from "../read/pages.ts";
import { unseen } from "./page.ts";

/** Words of one font on a page with one fault. */
export interface Unshown {
  readonly font: string;
  readonly fault: Fault;
  /** Each piece of text drawn with such a letter in it, as it reads, once. */
  readonly words: readonly string[];
}

/** What finds such words on the pages of one file, each font's glyphs read once. */
export function unshownIn(doc: ObjectDoc): (page: PageNode) => Unshown[] {
  const fonts = new Map<ObjRef, Agreed>();
  const agreedFor = (font: DrawFont): Agreed => {
    const ref = refOf(font.entry);
    const had = ref === null ? undefined : fonts.get(ref);
    const now = had ?? agreedOn(doc, font);
    if (ref !== null) fonts.set(ref, now);
    return now;
  };
  return (page) => {
    const found = new Map<string, Unshown & { readonly words: string[] }>();
    const show = (s: Show): void => {
      const { font } = s.state;
      if (font === null || !font.twoByte || unseen(s)) return;
      const agreed = agreedFor(font);
      const letters = s.glyphs.map((g) => ({ ch: font.char(g.code), fault: agreed(g.code) }));
      const odd = letters.find((l) => l.fault !== null && l.ch !== null && l.ch.trim() !== "");
      if (odd?.fault == null) return;
      const name = font.baseFont.replace(/^[A-Z]{6}\+/u, "");
      const one = found.get(`${name} ${odd.fault}`) ?? { font: name, fault: odd.fault, words: [] };
      found.set(`${name} ${odd.fault}`, one);
      const text = letters.map((l) => l.ch ?? "").join("").trim();
      if (!one.words.includes(text)) one.words.push(text);
    };
    walkContent(doc, contentStreams(doc, page).map((s) => doc.decoded(s)), page.resources, {
      paint: () => undefined,
      enters: () => true,
      mark: () => undefined,
      show,
    });
    return [...found.values()];
  };
}
