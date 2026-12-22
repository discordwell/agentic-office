// Words of a slide that run from the left again: typed in the place of Hebrew or Arabic ones, or as a new line beside
// them, whose a:pPr they took. A line some of whose words changed keeps its way, and so does a cell of a new row.
import type { PartName } from "@agentic-office/types";
import { partXml } from "../opc/index.ts";
import type { DeckState } from "../pieces/state.ts";
import { effectivePara, levelPara, type DeckModel, type PieceModel, type SlideModel, type TextAt } from "../pml/index.ts";
import type { ParagraphModel } from "../pml/model-text.ts";
import { A, attr, isEl, kid } from "../pml/xml.ts";
import { languageOfWords } from "../starters/language.ts";
import { holdsLeft, runsToLeft, turnsRight } from "../styles/direction.ts";
import { languageSlot } from "../styles/slots.ts";
import { childElements, elementRange, tagName } from "../xml/access.ts";
import type { XmlSplice } from "../xml/patch.ts";
import type { XmlTokens } from "../xml/tokenize.ts";
import { linesIn, wordsOf } from "./directions-lines.ts";
import { newEl, PPR_ATTRS, readEl, RPR_ATTRS, withAttr, writeEl, type El } from "./el.ts";
import { numberColumns } from "./table/cells.ts";

/** Whether a line that runs to the left is to run to the right, for its words and what stood `before`. */
export const runsBack = (words: string, before: string, inTable: boolean): boolean =>
  before.trim() === "" ? !inTable && runsToLeft(words) === false && !holdsLeft(words) : turnsRight(before, words);

/** The language of the words that run to the right in these parts: what they plainly are, else the one a run names. */
export function ownLanguage(next: DeckState, parts: readonly PartName[]): string {
  const named = parts.flatMap((part) => {
    const x = partXml(next.doc, part);
    return x?.ok === true ? [...x.xml.text.matchAll(/\slang="([^"]+)"/gu)].map((m) => m[1] ?? "") : [];
  }).find((tag) => languageSlot(tag) !== "bidi");
  const lines = [...linesIn(next.deck).values()].flat().filter((l) => runsToLeft(l) === false);
  const told = languageOfWords(lines.join("\n"));
  if (told === null || named?.split("-")[0] === told) return named ?? "en-US";
  return `${told}-${new Intl.Locale(told).maximize().region ?? told.toUpperCase()}`;
}

/** Paragraph `el`'s a:pPr as `next` makes it, and a new one where it has none. */
export function paraSplice(t: XmlTokens, el: number, next: (had: El) => El): XmlSplice {
  const pPr = kid(t, el, "pPr", A);
  if (pPr !== undefined) return { ...elementRange(t, pPr), text: writeEl(next(readEl(t, pPr))) };
  const from = t.start[el + 1] ?? 0;
  return { from, to: from, text: writeEl(next(newEl(`${tagName(t, el)}Pr`))) };
}

/** A line at the box's left edge again, but under a column of figures, and its runs' language where it was theirs. */
export function backSplices(
  t: XmlTokens,
  { deck, slide, at, table }: { deck: DeckModel; slide: SlideModel; at: TextAt; table: PieceModel | null },
  p: ParagraphModel,
  align: ReturnType<typeof effectivePara>["align"],
  language: string,
): XmlSplice[] {
  const given = levelPara(deck, slide, at, p.level);
  const cells = (table?.table?.rows ?? []).map((r) => r.cells.map((c) => c.text.paragraphs.map(wordsOf).join(" ")));
  const overFigures = "cell" in at && at.cell !== undefined && numberColumns(cells, cells.length > 1)[at.cell[1]] === true;
  const para = paraSplice(t, p.src.token, (had) => {
    const own = withAttr(had, "rtl", given?.rtl === true ? "0" : null, PPR_ATTRS);
    return align === "r" && !overFigures ? withAttr(own, "algn", given?.align === "l" ? null : "l", PPR_ATTRS) : own;
  });
  const runs = childElements(t, p.src.token).flatMap((r) => {
    const rPr = isEl(t, r, "r", A) ? kid(t, r, "rPr", A) : undefined;
    const lang = rPr === undefined ? undefined : attr(t, rPr, "lang");
    if (rPr === undefined || lang === undefined || languageSlot(lang) !== "bidi") return [];
    return [{ ...elementRange(t, rPr), text: writeEl(withAttr(readEl(t, rPr), "lang", language, RPR_ATTRS)) }];
  });
  return [para, ...runs];
}
