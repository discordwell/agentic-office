// A Word file as the check reads it: the paragraphs of its text in reading order, those of its tables and of its
// content controls included, and which of the old file's each of the new one's is. A table of contents' own entries are
// no text of the document: they are what its headings make them.
import type { OpenDocument, PageKind } from "@agentic-office/contracts";
import { words as plainWords } from "../../core/contents/parted.ts";
import { viewOf, type DocView, type ViewBlock, type ViewText, type WPara } from "../../core/index.ts";
import { paired, type Pairs } from "./pairs.ts";

export interface TextPara {
  /** Its place among the text's paragraphs. */
  readonly index: number;
  /** Its words, no object and no tab among them, and none a field fills in. */
  readonly words: string;
  /** The same with the words its fields show, as a reader sees it. */
  readonly said: string;
  readonly para: WPara;
  /** The view's block; null for a paragraph a content control holds. */
  readonly body: ViewText | null;
  readonly label: string | null;
  /** The heading's level, from 1; null for no heading. */
  readonly heading: number | null;
  readonly cell: boolean;
}

export interface WordRead {
  readonly doc: OpenDocument;
  readonly view: DocView;
  readonly paras: readonly TextPara[];
  /** By the token of its w:p in the main part. */
  readonly at: ReadonlyMap<number, TextPara>;
}

/** Whether a style, by its name, is one of a contents list's entries. */
export const isEntry = (style: string): boolean => /^toc \d$/iu.test(style);

const FIELD = /⟦field [^⟧]*⟧/gu;
const read = (text: string): Pick<TextPara, "words" | "said"> => ({ words: plainWords(text.replace(FIELD, "")), said: plainWords(text) });

function parasOf(blocks: readonly ViewBlock[]): Omit<TextPara, "index">[] {
  const spoken = new Set(blocks.flatMap((b) => (b.source.k === "p" ? [b.source.para] : [])));
  return blocks.flatMap((b): Omit<TextPara, "index">[] => {
    const body = b.body;
    // A section may end in a paragraph of no words, which the view shows as the break alone.
    if (b.source.k === "sect") return spoken.has(b.source.para) ? [] : [{ words: "", said: "", para: b.source.para, body: null, label: null, heading: null, cell: false }];
    if (body.k === "text" && b.source.k === "p")
      return isEntry(body.style)
        ? []
        : [{ ...{ ...read(body.text), para: b.source.para, body, cell: body.cell !== null }, label: body.list?.label ?? null, heading: body.headingLevel }];
    if (body.k !== "opaque") return [];
    return (body.held ?? []).map((h) => ({ ...read(h.text), para: h.para, body: null, label: h.label, heading: null, cell: false }));
  });
}

/** Every finder of a check reads the same two files. */
const reads = new WeakMap<OpenDocument, WordRead>();

export function wordRead(doc: OpenDocument): WordRead {
  const hit = reads.get(doc);
  if (hit !== undefined) return hit;
  const view = viewOf(doc);
  const blocks = view.stories.find((s) => s.scope === "body")?.blocks ?? [];
  const paras = parasOf(blocks).map((p, index): TextPara => ({ ...p, index }));
  const done: WordRead = { doc, view, paras, at: new Map(paras.map((p) => [p.para.at, p] as const)) };
  reads.set(doc, done);
  return done;
}

/** The words of its text, and of its headers and footers. */
export const linesOf = ({ paras, view }: WordRead): string[] => [
  ...paras.map((p) => p.words),
  ...view.stories.filter((s) => /^(?:hdr|ftr)/u.test(s.scope)).flatMap((s) => parasOf(s.blocks).map((p) => p.words)),
];
/** The paragraphs with words of one of its headers or footers. */
export const spokenIn = ({ view }: WordRead, scope: string): TextPara[] =>
  view.stories.filter((s) => s.scope === scope).flatMap((s) => parasOf(s.blocks)).map((p, index) => ({ ...p, index })).filter((p) => p.words !== "");
/** The lines of one of its headers or footers as a reader sees them, none that is empty. */
export const storyLines = ({ view }: WordRead, scope: string): string[] =>
  view.stories.filter((s) => s.scope === scope).flatMap((s) => parasOf(s.blocks).flatMap((p) => (p.said === "" ? [] : [p.said])));

/** A header or a footer as a section shows it: its story, on which of the section's pages, and its lines without what fields show. */
export interface Head {
  readonly scope: string;
  readonly at: "header" | "footer";
  readonly section: number;
  readonly pages: PageKind;
  readonly lines: readonly string[];
}
export const headsShown = ({ view }: WordRead): Head[] =>
  view.stories.flatMap((s): Head[] => {
    const at = s.scope.startsWith("hdr") ? "header" : s.scope.startsWith("ftr") ? "footer" : null;
    const lines = at === null ? [] : parasOf(s.blocks).map((p) => p.words);
    return at === null ? [] : (view.wdoc.stories.find((x) => x.scope === s.scope)?.shows ?? []).map(({ section, pages }) => ({ scope: s.scope, at, section, pages, lines }));
  });

/** Whether a page ends in the paragraph, or before it. */
export const breaks = (p: WPara): boolean => p.para.pageBreak === true || p.sect >= 0 || p.pieces.some((x) => x.k === "object" && x.construct === "break.page");

export type ParaPairs = Pairs<TextPara>;
const spoken = (r: WordRead): TextPara[] => r.paras.filter((p) => p.words !== "");
export const pairedParas = (was: WordRead, now: WordRead): ParaPairs => paired(spoken(was), spoken(now), (p) => p.words);
