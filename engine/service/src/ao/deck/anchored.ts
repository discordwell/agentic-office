// Where a piece's words stand in its height, as its line shows it where that is not the usual place for its kind:
// `anchored middle` on a text box, whose words start at its top, `anchored top` on a shape, whose words stand in its
// middle, and either on a placeholder where its layout has them elsewhere. A save writes it (cli/src/deck/diff-outline.ts).
import { effectiveBody, type DeckModel, type PieceModel, type SlideModel } from "../../core/pml/index.ts";

export type AnchoredAt = "top" | "middle" | "bottom";
const SHOWN: Readonly<Record<string, AnchoredAt>> = { t: "top", ctr: "middle", b: "bottom" };

const FACT = /^anchored (top|middle|bottom)$/u;
export const isAnchored = (fact: string): boolean => FACT.test(fact);
/** What the fact sets; null for any other. */
export const anchoredAsked = (fact: string): AnchoredAt | null => (FACT.exec(fact)?.[1] as AnchoredAt | undefined) ?? null;

/** The ways people say it: `anchor middle`, `vertical-align: center`, `vertically centered`, `centred vertically`, `middle`. */
const WAYS: readonly RegExp[] = [
  /^(?:vertical(?:ly)?[ -]?)?(?:anchor(?:ed|ing)?|align(?:ed|ment)?):? (?:(?:at|to|in) )?(?:the )?(top|middle|cent(?:er|re)|bottom)$/iu,
  /^(?:valign|v-align):? (top|middle|cent(?:er|re)|bottom)$/iu,
  /^vertically (cent(?:er|re))e?d$/iu,
  /^(cent(?:er|re))e?d vertically$/iu,
  /^(top|middle|bottom)(?:[ -]aligned)?$/iu,
];

/** The fact in the folder's form for one a person writes another way; null for none. */
export function anchoredMeant(fact: string): string | null {
  const said = WAYS.map((w) => w.exec(fact)?.[1]?.toLowerCase()).find((x) => x !== undefined);
  // `align center` is across, as a line's `centered` is.
  if (said === undefined || (said.startsWith("cent") && /^align/iu.test(fact))) return null;
  return `anchored ${said.startsWith("cent") ? "middle" : said}`;
}

const hasWords = (p: PieceModel): boolean =>
  p.text?.paragraphs.some((x) => x.runs.some((r) => r.kind !== "text" || r.text.trim() !== "")) === true;

/** Each piece of the slide, members included, whose words stand elsewhere than those of its kind do, with the fact. */
export function anchoredFacts(deck: DeckModel, slide: SlideModel): Map<PieceModel, string> {
  const out = new Map<PieceModel, string>();
  const usual = (p: PieceModel): string => {
    if (p.placeholder === null || p.text === null) return p.kind === "text" ? "t" : "ctr";
    const unsaid = { ...p, text: { ...p.text, bodyPr: { ...p.text.bodyPr, anchor: null } } };
    return effectiveBody(deck, slide, unsaid).anchor ?? "t";
  };
  const visit = (ps: readonly PieceModel[]): void => {
    for (const p of ps) {
      if ((p.kind === "text" || p.kind === "shape") && hasWords(p)) {
        const now = effectiveBody(deck, slide, p).anchor ?? "t";
        const shown = SHOWN[now];
        if (shown !== undefined && now !== usual(p)) out.set(p, `anchored ${shown}`);
      }
      visit(p.children);
    }
  };
  visit(slide.pieces);
  return out;
}
