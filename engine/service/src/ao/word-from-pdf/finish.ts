// The last step of a Word file made from a PDF: what the lines of its folder have no words for is written into the
// parts the Word writer made. Its lists, whose items came through the folder marked (numbering.ts), its headers and
// footers (head-parts.ts), its tables' type where it is not body text's (cells.ts), and the direction of its Hebrew
// and Arabic (right-to-left.ts). A file with none of them is left as it is.
import { DEFAULT_LIMITS, openPackage, packageParts, partXml, replaceParts, savePackage } from "../../core/opc/index.ts";
import { letterCounts } from "../../core/styles/direction.ts";
import { celled, withCellStyles, type CellFace } from "./cells.ts";
import type { SectionHeads } from "./head-lines.ts";
import { withHeads } from "./head-parts.ts";
import { numbered, unguarded, withLists, type PlacedList } from "./numbering.ts";
import { storySet, stylesSet, textOf } from "./right-to-left.ts";

const STORY = /(?:^|\/)(?:document|header\d*|footer\d*|footnotes|endnotes)\.xml$/u;
const count = (text: string, script: RegExp): number => (text.match(script) ?? []).length;

export interface Finish {
  readonly lists: readonly PlacedList[];
  /** Each section's headers and footers, in order. */
  readonly heads: readonly SectionHeads[];
  /** Each table's font and size, in order, where they are not body text's; null where they are. */
  readonly tables: readonly (CellFace | null)[];
  /** The white between each section's columns, in points; null for a section with none. */
  readonly gaps: readonly (number | null)[];
  /** Most of its words run left, and its columns, margins and tabs were written from the right. */
  readonly mirrored: boolean;
}

/** The document with the white between its sections' columns, where it was written with Word's own half an inch. */
function gapped(xml: string, gaps: readonly (number | null)[]): string {
  let k = -1;
  return xml.replace(/<w:sectPr\b[\s\S]*?<\/w:sectPr>/gu, (section) => {
    const gap = gaps[++k];
    return gap == null ? section : section.replace(/(<w:cols [^>]*w:space=")\d+"/u, `$1${Math.round(gap * 20)}"`);
  });
}

/** The finished file's bytes, or null where the Word writer's are the file. */
export function finishedFile(bytes: Uint8Array, { lists, heads, tables, gaps, mirrored }: Finish): Uint8Array | null {
  const opened = openPackage(bytes, DEFAULT_LIMITS);
  if (!opened.ok) return null;
  const own = packageParts(opened.doc).flatMap((p) => {
    const read = p.xml === null ? undefined : partXml(opened.doc, p.name);
    return read?.ok === true ? [{ part: p.name, text: read.xml.text }] : [];
  });
  const was = new Map(own.map((p) => [p.part, p.text]));
  const parts = withHeads(opened.doc, own, heads);
  const words = parts.filter((p) => STORY.test(p.part)).map((p) => textOf(p.text)).join(" ");
  const left = letterCounts(words).left > 0;
  const hebrew = count(words, /\p{Script=Hebrew}/gu) > count(words, /\p{Script=Arabic}/gu);
  const numbering = parts.find((p) => /\/numbering\.xml$/u.test(p.part));
  const made = withLists(numbering?.text ?? "", numbering === undefined ? [] : lists);
  const edits = parts.flatMap(({ part, text }) => {
    const main = /\/document\.xml$/u.test(part);
    let next = main ? celled(gapped(text, gaps), tables) : text;
    if (STORY.test(part)) next = unguarded(numbered(next, lists, made.ids));
    if (STORY.test(part) && left) next = storySet(next, mirrored, !main);
    if (/\/styles\.xml$/u.test(part)) next = withCellStyles(left ? stylesSet(text, mirrored, hebrew) : text, tables);
    if (part === numbering?.part) next = made.xml;
    return next === was.get(part) ? [] : [{ part, text: next }];
  });
  if (edits.length === 0) return null;
  const file = replaceParts(opened.doc, edits);
  return file.ok ? savePackage(file.doc) : null;
}
