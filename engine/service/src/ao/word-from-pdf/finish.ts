// The last step of a Word file made from a PDF: what the lines of its folder have no words for is written into the
// parts the Word writer made. Its lists, whose items came through the folder marked (numbering.ts), and the direction
// of its Hebrew and Arabic (right-to-left.ts). A file with neither is left as it is.
import { DEFAULT_LIMITS, openPackage, packageParts, partXml, replaceParts, savePackage } from "../../core/opc/index.ts";
import { letterCounts } from "./bidi.ts";
import { numbered, unguarded, withLists, type PlacedList } from "./numbering.ts";
import { storySet, stylesSet, textOf } from "./right-to-left.ts";

const STORY = /(?:^|\/)(?:document|header\d*|footer\d*|footnotes|endnotes)\.xml$/u;
const count = (text: string, script: RegExp): number => (text.match(script) ?? []).length;

export interface Finish {
  readonly lists: readonly PlacedList[];
  /** Most of its words run left, and its columns, margins and tabs were written from the right. */
  readonly mirrored: boolean;
}

/** The finished file's bytes, or null where the Word writer's are the file. */
export function finishedFile(bytes: Uint8Array, { lists, mirrored }: Finish): Uint8Array | null {
  const opened = openPackage(bytes, DEFAULT_LIMITS);
  if (!opened.ok) return null;
  const parts = packageParts(opened.doc).flatMap((p) => {
    const read = p.xml === null ? undefined : partXml(opened.doc, p.name);
    return read?.ok === true ? [{ part: p.name, text: read.xml.text }] : [];
  });
  const words = parts.filter((p) => STORY.test(p.part)).map((p) => textOf(p.text)).join(" ");
  const left = letterCounts(words).left > 0;
  const hebrew = count(words, /\p{Script=Hebrew}/gu) > count(words, /\p{Script=Arabic}/gu);
  const numbering = parts.find((p) => /\/numbering\.xml$/u.test(p.part));
  const made = withLists(numbering?.text ?? "", numbering === undefined ? [] : lists);
  const edits = parts.flatMap(({ part, text }) => {
    let next = text;
    if (STORY.test(part)) next = unguarded(numbered(text, lists, made.ids));
    if (STORY.test(part) && left) next = storySet(next, mirrored);
    if (/\/styles\.xml$/u.test(part) && left) next = stylesSet(text, mirrored, hebrew);
    if (part === numbering?.part) next = made.xml;
    return next === text ? [] : [{ part, text: next }];
  });
  if (edits.length === 0) return null;
  const file = replaceParts(opened.doc, edits);
  return file.ok ? savePackage(file.doc) : null;
}
