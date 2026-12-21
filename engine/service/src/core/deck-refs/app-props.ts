// docProps/app.xml after a slide op: the Slides, Notes and HiddenSlides counts, and the slide titles at the end of
// TitlesOfParts with their HeadingPairs count and the vector's size, when the part has them. Nothing else there
// changes. The titles' pair is the last of HeadingPairs, as PowerPoint writes fonts, then themes, then slide titles;
// its name is in the saving application's language, so it is found by its place and its count, never by its name
// (inferred from saved decks' app.xml, not from a schema). A slide that stays keeps its title entry as written; a new
// slide's is its title, or "PowerPoint Presentation" for one with none (PowerPoint's own word, from memory of saved
// decks; inferred). At the turn's save a slide the turn retitled takes its new title there too, so a title the user
// replaced leaves the file (as the workbook's orphaned strings do).
import type { OpenDocument } from "@agentic-office/contracts";
import type { PartName, SlideKey } from "@agentic-office/types";
import { relationshipsOf, type PartEdit } from "../opc/index.ts";
import { hasText } from "../pieces/members.ts";
import { plainText } from "../pieces/text.ts";
import type { DeckModel, ParagraphModel, SlideModel } from "../pml/index.ts";
import { EXT_PROPS, kid, kids } from "../pml/xml.ts";
import { relOfType } from "../sml/book-parts.ts";
import { attributesOf, childElements, elementRange, textContent } from "../xml/access.ts";
import { escapeText } from "../xml/escape.ts";
import { spliceXml, type XmlSplice } from "../xml/patch.ts";
import type { XmlTokens } from "../xml/tokenize.ts";
import { partTokens } from "./slide-holders.ts";
import { insertLast, prefixed, setText } from "./xml-edits.ts";

const VT = "http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes";
export const UNTITLED = "PowerPoint Presentation";

/** The paragraphs with words of a slide's title or centred title placeholder. */
function titleLines(slide: SlideModel): readonly ParagraphModel[] {
  const t = slide.pieces.find(
    (p) => p.placeholder?.type === "title" || p.placeholder?.type === "ctrTitle",
  );
  return t?.text?.paragraphs.filter(hasText) ?? [];
}

/** A slide's title: its title or centred title placeholder's text, its lines joined by spaces, or null. */
export function titleText(slide: SlideModel): string | null {
  const words = titleLines(slide).map(plainText);
  return words.length === 0 ? null : words.join(" ");
}

/** A paragraph as TitlesOfParts lists it: a line break in it is a space. */
const listed = (p: ParagraphModel): string =>
  p.runs.map((r) => (r.kind === "break" ? " " : plainText({ ...p, runs: [r] }))).join("");

/**
 * A slide's title as TitlesOfParts lists it, or PowerPoint's word for a slide with none. A line break in it is a
 * space, as PowerPoint lists one (a saved deck whose title ends in a break lists it ending in a space).
 */
export function titleOfSlide(slide: SlideModel): string {
  const lines = titleLines(slide).map(listed);
  return lines.length === 0 ? UNTITLED : lines.join(" ");
}

/** The extended-properties part, when the package has one. */
export function appPropsPart(doc: OpenDocument): PartName | null {
  return relOfType(relationshipsOf(doc, null), "extended-properties")?.part ?? null;
}

function countSplices(t: XmlTokens, deck: DeckModel): XmlSplice[] {
  const counts: readonly (readonly [string, number])[] = [
    ["Slides", deck.slides.length],
    ["Notes", deck.slides.filter((s) => s.notes !== null).length],
    ["HiddenSlides", deck.slides.filter((s) => s.hidden).length],
  ];
  return counts.flatMap(([name, n]) => {
    const s = setText(t, kid(t, t.root, name, EXT_PROPS), String(n));
    return s === null ? [] : [s];
  });
}

/** The vector inside a HeadingPairs or TitlesOfParts element. */
const vectorOf = (t: XmlTokens, name: string): number | undefined => {
  const el = kid(t, t.root, name, EXT_PROPS);
  return el === undefined ? undefined : kid(t, el, "vector", VT);
};

/** The slide titles' pair of HeadingPairs and the TitlesOfParts entries it counts, when the part lines them up. */
function titlesOf(
  t: XmlTokens,
  slides: number,
): { count: number; titles: number; total: number; old: number[] } | null {
  const pairs = vectorOf(t, "HeadingPairs");
  const titles = vectorOf(t, "TitlesOfParts");
  if (pairs === undefined || titles === undefined) return null;
  const counts = kids(t, pairs, "variant", VT).flatMap((v) => {
    const i4 = kid(t, v, "i4", VT);
    return i4 === undefined ? [] : [{ el: i4, n: Number(textContent(t, i4)) }];
  });
  const last = counts.at(-1);
  const entries = childElements(t, titles);
  const total = counts.reduce((a, c) => a + c.n, 0);
  if (last === undefined || last.n !== slides || total !== entries.length) return null;
  return { count: last.el, titles, total, old: entries.slice(entries.length - last.n) };
}

function titleSplices(t: XmlTokens, before: readonly SlideKey[], after: DeckModel): XmlSplice[] {
  const found = titlesOf(t, before.length);
  if (found === null) return [];
  const { old, titles } = found;
  const text = (el: number): string =>
    t.source.slice(elementRange(t, el).from, elementRange(t, el).to);
  const lpstr = prefixed(t, titles, "lpstr");
  const xml = after.slides
    .map((s) => {
      const kept = old[before.indexOf(s.key)];
      return kept === undefined
        ? `<${lpstr}>${escapeText(titleOfSlide(s))}</${lpstr}>`
        : text(kept);
    })
    .join("");
  const first = old[0];
  const end = old.at(-1);
  const out: XmlSplice[] = [];
  if (first === undefined || end === undefined) out.push(insertLast(t, titles, xml));
  else if (xml !== old.map(text).join(""))
    out.push({ from: elementRange(t, first).from, to: elementRange(t, end).to, text: xml });
  const count = setText(t, found.count, String(after.slides.length));
  if (count !== null) out.push(count);
  const size = attributesOf(t, titles).find((a) => a.name === "size");
  const want = String(found.total - old.length + after.slides.length);
  if (size !== undefined && size.raw !== want)
    out.push({ from: size.valueStart, to: size.valueEnd, text: want });
  return out;
}

/** docProps/app.xml's splices for the deck after a batch of slide ops, `before` the slide order the batch began on. */
export function appPropsSplices(
  doc: OpenDocument,
  before: readonly SlideKey[],
  after: DeckModel,
): { readonly part: PartName; readonly splices: readonly XmlSplice[] } | null {
  const part = appPropsPart(doc);
  const t = part === null ? null : partTokens(doc, part);
  if (part === null || t === null) return null;
  const splices = [...countSplices(t, after), ...titleSplices(t, before, after)];
  return splices.length === 0 ? null : { part, splices };
}

/**
 * docProps/app.xml for the turn's save: each slide whose title differs from the base's takes its title now in
 * TitlesOfParts. Null when the part lists no slide titles in the draft's order, or no slide was retitled.
 */
export function retitledParts(
  doc: OpenDocument,
  base: DeckModel,
  draft: DeckModel,
): PartEdit | null {
  const part = appPropsPart(doc);
  const t = part === null ? null : partTokens(doc, part);
  const found = t === null ? null : titlesOf(t, draft.slides.length);
  if (part === null || t === null || found === null) return null;
  const was = new Map(base.slides.map((s) => [s.key, titleText(s)] as const));
  const splices = draft.slides.flatMap((s, i) => {
    if (!was.has(s.key) || was.get(s.key) === titleText(s)) return [];
    const edit = setText(t, found.old[i], titleOfSlide(s));
    return edit === null ? [] : [edit];
  });
  return splices.length === 0 ? null : { part, text: spliceXml(t.source, splices) };
}
