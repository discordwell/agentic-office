// Which way new words run. PowerPoint draws a paragraph of Hebrew or Arabic from its box's right edge, its full stop at
// the left, only where its a:pPr says so (rtl, and algn for the edge), and a table's first column at the right where its
// a:tblPr does. A write's words of such a script are written so, and other words typed in the place of such, or as a new
// line beside them, run from the left again (directions-back.ts). What stands in the deck keeps its direction, and a deck
// whose own words of such a script all run from the left gets its new ones as those are.
import type { PartName } from "@agentic-office/types";
import { partXml, replaceParts } from "../opc/index.ts";
import type { DeckState } from "../pieces/state.ts";
import {
  effectivePara,
  readDeck,
  type DeckModel,
  type PieceModel,
  type SlideModel,
  type TextAt,
} from "../pml/index.ts";
import type { ParagraphModel, TextBody } from "../pml/model-text.ts";
import { A, attr, isEl, kid } from "../pml/xml.ts";
import { leftLanguage, runsToLeft, tableTurns } from "../styles/direction.ts";
import { backSplices, ownLanguage, paraSplice, runsBack } from "./directions-back.ts";
import { bodiesOf, lineBefore, linesIn, wordsOf, type Body } from "./directions-lines.ts";
import { childElements, elementRange, tagName } from "../xml/access.ts";
import { spliceXml, type XmlSplice } from "../xml/patch.ts";
import type { XmlTokens } from "../xml/tokenize.ts";
import { newEl, PPR_ATTRS, readEl, RPR_ATTRS, withAttr, writeEl } from "./el.ts";

/** The deck's paragraphs whose words run left, and whether any of them says so. */
function standing(deck: DeckModel): { readonly words: ReadonlySet<string>; readonly said: boolean } {
  const words = new Set<string>();
  let said = false;
  for (const slide of deck.slides)
    for (const { at, text } of bodiesOf(slide))
      text.paragraphs.forEach((p, i) => {
        const line = wordsOf(p);
        if (runsToLeft(line) !== true) return;
        words.add(line);
        said ||= effectivePara(deck, slide, at, i).rtl;
      });
  return { words, said };
}

/** Whether the deck has words of such a script and all of them run from the left, as its new ones then do. */
export function standsFromLeft(deck: DeckModel): boolean {
  const { words, said } = standing(deck);
  return words.size > 0 && !said;
}

/** A paragraph from the right: its a:pPr, at the box's right edge where it stood at its left. */
const leftward = (t: XmlTokens, el: number, atLeft: boolean): XmlSplice =>
  paraSplice(t, el, (had) => withAttr(atLeft ? withAttr(had, "algn", "r", PPR_ATTRS) : had, "rtl", "1", PPR_ATTRS));

/** Table piece `p`'s properties; undefined where the file gives it none. */
const tableProps = (t: XmlTokens, p: PieceModel): number | undefined =>
  ["graphic", "graphicData", "tbl", "tblPr"].reduce<number | undefined>(
    (el, name) => (el === undefined ? undefined : kid(t, el, name, A)),
    p.src.token,
  );

/**
 * Table piece `p`'s first column at the right where a new one's words run left, and one of the deck's (`before`, its
 * lines then) at the side its new words start from; nothing where it stands so.
 */
function tableSplice(t: XmlTokens, p: PieceModel, before: readonly string[] | undefined, now: readonly string[]): XmlSplice[] {
  const at = tableProps(t, p);
  if (at === undefined) return [];
  const right = ["1", "true"].includes(attr(t, at, "rtl") ?? "");
  const turns = before === undefined ? !right && runsToLeft(now.join(" ")) === true : tableTurns(right, before, now);
  return turns ? [{ ...elementRange(t, at), text: writeEl(withAttr(readEl(t, at), "rtl", right ? null : "1", ["rtl"])) }] : [];
}

/** The language of each run whose letters run left, where it names one written in other letters. */
function languageSplices(t: XmlTokens, el: number): XmlSplice[] {
  return childElements(t, el).flatMap((r) => {
    const rPr = isEl(t, r, "r", A) ? kid(t, r, "rPr", A) : undefined;
    const words = kid(t, r, "t", A);
    if (rPr === undefined || words === undefined) return [];
    const to = leftLanguage(t.source.slice(t.start[words] ?? 0, t.start[t.pair[words] ?? words] ?? 0), attr(t, rPr, "lang"));
    return to === null ? [] : [{ ...elementRange(t, rPr), text: writeEl(withAttr(readEl(t, rPr), "lang", to, RPR_ATTRS)) }];
  });
}

/** `next`, the written deck, with the directions of the words `draft` does not hold; a string is a fault. */
export function withDirections(
  draft: DeckState,
  next: DeckState,
  parts: readonly PartName[],
): { readonly state: DeckState; readonly turned: boolean } | string {
  const same = { state: next, turned: false };
  const written = next.deck.slides.flatMap((slide) =>
    parts.includes(slide.part) || (slide.notes !== null && parts.includes(slide.notes.part))
      ? bodiesOf(slide).map((b) => ({ slide, ...b }))
      : [],
  );
  const left = (b: Body): boolean => b.text.paragraphs.some((p) => runsToLeft(wordsOf(p)) === true);
  const old = standing(draft.deck);
  if (old.words.size === 0 ? !written.some(left) : !old.said) return same;
  const before = linesIn(draft.deck);
  const now = linesIn(next.deck);
  const language = ownLanguage(next, parts);
  const splices = new Map<PartName, XmlSplice[]>();
  const put = (part: PartName, all: readonly XmlSplice[]): void => {
    if (all.length > 0) splices.set(part, [...(splices.get(part) ?? []), ...all]);
  };
  const tables = new Set<PieceModel>();
  for (const { slide, at, text, table, home } of written) {
    const part = "notes" in at ? slide.notes?.part : slide.part;
    const x = part === undefined ? undefined : partXml(next.doc, part);
    if (part === undefined || x?.ok !== true) continue;
    const t = x.xml.tokens;
    const place = `${slide.key} ${home}`;
    const [was, lines] = [before.get(place), now.get(place) ?? []];
    const inLeft = runsToLeft((table === null ? text.paragraphs.map(wordsOf) : lines).join(" ")) === true;
    if (table !== null && !tables.has(table)) {
      tables.add(table);
      put(part, tableSplice(t, table, was, lines));
    }
    text.paragraphs.forEach((p, i) => {
      const words = wordsOf(p);
      const way = runsToLeft(words);
      const { rtl, align } = effectivePara(next.deck, slide, at, i);
      if (rtl && runsBack(words, lineBefore(was, lines, words), table !== null))
        put(part, backSplices(t, { deck: next.deck, slide, at, table }, p, align, language));
      if (rtl || !(way ?? (inLeft && words.trim() !== "")) || old.words.has(words)) return;
      put(part, [leftward(t, p.src.token, align === "l"), ...languageSplices(t, p.src.token)]);
    });
  }
  if (splices.size === 0) return same;
  const edits = [...splices].map(([part, list]) => {
    const x = partXml(next.doc, part);
    return { part, text: spliceXml(x?.ok === true ? x.xml.text : "", [...list].sort((a, b) => a.from - b.from)) };
  });
  const done = replaceParts(next.doc, edits);
  if (!done.ok) return `directions: ${done.refusal.reason} ${done.refusal.detail}`;
  const read = readDeck(done.doc);
  if (!read.ok) return `directions: ${read.refusal.reason} ${read.refusal.detail}`;
  return { state: { ...next, doc: done.doc, deck: read.model }, turned: true };
}
