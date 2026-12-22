// Which way new words run. PowerPoint draws a paragraph of Hebrew or Arabic from its box's right edge, its full stop at
// the left, only where its a:pPr says so (rtl, and algn for the edge), and a table's first column at the right where its
// a:tblPr does. A write's words of such a script are written so. What stands in the deck keeps its direction, and a
// deck whose own words of such a script all run from the left gets its new ones as those are.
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
import { leftLanguage, runsToLeft } from "../styles/direction.ts";
import { childElements, elementRange, tagName } from "../xml/access.ts";
import { spliceXml, type XmlSplice } from "../xml/patch.ts";
import type { XmlTokens } from "../xml/tokenize.ts";
import { newEl, PPR_ATTRS, readEl, RPR_ATTRS, withAttr, writeEl } from "./el.ts";

interface Body {
  readonly at: TextAt;
  readonly text: TextBody;
  /** The piece whose table holds it. */
  readonly table: PieceModel | null;
}

/** Every text of a slide: its pieces', their tables' cells' and its notes'. */
function bodiesOf(slide: SlideModel): Body[] {
  const inside = (pieces: readonly PieceModel[], path: readonly number[]): Body[] =>
    pieces.flatMap((p, i) => {
      const piece = [...path, i];
      return [
        ...(p.text === null ? [] : [{ at: { piece }, text: p.text, table: null }]),
        ...(p.table?.rows ?? []).flatMap((r, row) =>
          r.cells.map((c, col) => ({ at: { piece, cell: [row, col] as const }, text: c.text, table: p })),
        ),
        ...inside(p.children, piece),
      ];
    });
  const notes = slide.notes?.body ?? null;
  return [...inside(slide.pieces, []), ...(notes === null ? [] : [{ at: { notes: true as const }, text: notes, table: null }])];
}

const wordsOf = (p: ParagraphModel): string =>
  p.runs.map((r) => (r.kind === "text" || r.kind === "field" ? r.text : " ")).join("");
const tableWords = (p: PieceModel): string =>
  (p.table?.rows ?? []).flatMap((r) => r.cells.flatMap((c) => c.text.paragraphs.map(wordsOf))).join(" ");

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
function paraSplice(t: XmlTokens, el: number, atLeft: boolean): XmlSplice {
  const pPr = kid(t, el, "pPr", A);
  const had = pPr === undefined ? newEl(`${tagName(t, el)}Pr`) : readEl(t, pPr);
  const text = writeEl(withAttr(atLeft ? withAttr(had, "algn", "r", PPR_ATTRS) : had, "rtl", "1", PPR_ATTRS));
  if (pPr !== undefined) return { ...elementRange(t, pPr), text };
  const from = t.start[el + 1] ?? 0;
  return { from, to: from, text };
}

/** Table piece `p`'s first column at the right; nothing where the file gives it no properties. */
function tableSplice(t: XmlTokens, p: PieceModel): XmlSplice[] {
  const at = ["graphic", "graphicData", "tbl", "tblPr"].reduce<number | undefined>(
    (el, name) => (el === undefined ? undefined : kid(t, el, name, A)),
    p.src.token,
  );
  return at === undefined ? [] : [{ ...elementRange(t, at), text: writeEl(withAttr(readEl(t, at), "rtl", "1", ["rtl"])) }];
}

/** Whether slide `key` of the deck has a table with the piece id. */
const hasTable = (deck: DeckModel, key: SlideModel["key"], id: number): boolean => {
  const inside = (pieces: readonly PieceModel[]): boolean =>
    pieces.some((p) => (p.table !== null && p.fileId === id) || inside(p.children));
  return inside(deck.slides.find((s) => s.key === key)?.pieces ?? []);
};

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
  if (!written.some(left)) return same;
  const old = standing(draft.deck);
  if (old.words.size > 0 && !old.said) return same;
  const splices = new Map<PartName, XmlSplice[]>();
  const put = (part: PartName, all: readonly XmlSplice[]): void => {
    if (all.length > 0) splices.set(part, [...(splices.get(part) ?? []), ...all]);
  };
  const tables = new Set<PieceModel>();
  for (const { slide, at, text, table } of written) {
    const part = "notes" in at ? slide.notes?.part : slide.part;
    const x = part === undefined ? undefined : partXml(next.doc, part);
    if (part === undefined || x?.ok !== true) continue;
    const t = x.xml.tokens;
    const inLeft = runsToLeft(table === null ? text.paragraphs.map(wordsOf).join(" ") : tableWords(table)) === true;
    if (table !== null && inLeft && !tables.has(table) && !hasTable(draft.deck, slide.key, table.fileId)) {
      tables.add(table);
      put(part, tableSplice(t, table));
    }
    text.paragraphs.forEach((p, i) => {
      const words = wordsOf(p);
      const way = runsToLeft(words);
      const { rtl, align } = effectivePara(next.deck, slide, at, i);
      if (rtl || !(way ?? (inLeft && words.trim() !== "")) || old.words.has(words)) return;
      put(part, [paraSplice(t, p.src.token, align === "l"), ...languageSplices(t, p.src.token)]);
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
