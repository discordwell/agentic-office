// The face that draws the East Asian letters of words new to a slide, which a run names apart from its a:latin: where
// the deck's slides name one by hand (pieces/shown-face.ts), words that name none stand in another face beside them.
import type { TextRole } from "@agentic-office/contracts";
import { lettersIn } from "@agentic-office/contracts/marks";
import { shownEastAsian, shownFace } from "../pieces/shown-face.ts";
import type { DeckModel, SlideModel } from "../pml/index.ts";
import { A } from "../pml/xml.ts";
import { escapeAttribute } from "../xml/escape.ts";
import { faced } from "./class-unsaid.ts";
import { newEl, RPR_KIDS, withKid, type El } from "./el.ts";
import type { Item } from "./para.ts";

interface Faces {
  readonly face?: string;
  /** For East Asian letters alone. */
  readonly eastAsia?: string;
}

/** The face new words of the role state for their East Asian letters on the slide; null for the theme's. */
export const eastAsianOn = (deck: DeckModel, slide: SlideModel, role: TextRole | null = "text"): string | null =>
  role === null || role === "notes"
    ? null
    : shownEastAsian(deck, slide.master, role === "title" || role === "cover.title" ? "title" : "text");

/** The faces new words on the slide state, each where the deck's slides show another than the theme's. */
export function facesOn(deck: DeckModel, slide: SlideModel): Faces {
  const [face, eastAsia] = [shownFace(deck, slide.master), eastAsianOn(deck, slide)];
  return { ...(face === null ? {} : { face }), ...(eastAsia === null ? {} : { eastAsia }) };
}

/** The a:ea of a run of `text`; nothing where it has no letter for it. */
export const eastAsianXml = (pfx: string, face: string | null | undefined, text: string): string =>
  face == null || lettersIn(text, "eastAsia") === 0 ? "" : `<${pfx}ea typeface="${escapeAttribute(face)}"/>`;

/** `rPr`, for a run of `text`, naming `face` for its East Asian letters where it names none for them itself. */
export function eastAsianFaced(rPr: El | null, face: string | null, text: string, pfx: string): El | null {
  const xml = eastAsianXml(pfx, face, text);
  if (xml === "" || rPr?.kids.some((k) => k.ns === A && k.local === "ea") === true) return rPr;
  return withKid(rPr ?? newEl(`${pfx}rPr`), ["ea"], A, { local: "ea", xml }, RPR_KIDS);
}

/** The runs naming the faces, each where its words are drawn in it. */
export const facedAll = (items: readonly Item[], { face, eastAsia }: Faces, pfx: string): Item[] =>
  items.map((x) => {
    if (x.kind !== "run") return x;
    const rPr = face === undefined ? x.rPr : faced(x.rPr, face, pfx);
    return { ...x, rPr: eastAsianFaced(rPr, eastAsia ?? null, x.text, pfx) };
  });

/** Whether a line's words hold East Asian letters. */
export const holdsEastAsian = (items: readonly Item[]): boolean => items.some((x) => lettersIn(x.text, "eastAsia") > 0);
