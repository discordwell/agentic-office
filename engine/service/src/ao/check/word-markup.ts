// The marks a script's source leaves in the words of a Word file (markup-in.ts). A text that is about such marks, or sets
// them as code, means them.
import type { OpenDocument } from "@agentic-office/contracts";
import { aboutMarkup, lessTimes, markupOf, type Markup } from "./markup-in.ts";
import { allLooks } from "../../folder/docx/parse/index.ts";
import { wordRead, type TextPara, type WordRead } from "./word-read.ts";

const CODE_STYLE = /code|html|verbatim|source|listing|preformat/iu;
const CODE_FACE = /courier|consol|mono|menlo|monaco|lucida sans typewriter/iu;

/** Whether a paragraph is set as code, by its style or by the face of any of its letters. */
const isCode = (p: TextPara): boolean =>
  CODE_STYLE.test(p.body?.style ?? "") || p.para.pieces.some((x) => x.k === "text" && CODE_FACE.test(x.props.font ?? ""));

/** A [ ] that starts a line and has words after it, and any. */
const STARTS = /(?<=^|↵) *\[([^\]↵]+)\] (?=[\p{Lu}\p{N}])[^↵]*/gu;
const BRACKETS = /\[([^\]↵]+)\]/gu;
/** Names of styles that are things to fill in as well. */
const TO_FILL = /^(?:date|signature|closing|salutation)$/iu;

/**
 * The marks of a whole line that ao's own text of the file starts one with, `[Title] The year` or `[centered] The year`,
 * where they stand as words: the names of its paragraphs' styles and the words of a look. In a text with other words in
 * [ ], which are its own or to be filled in, none.
 */
function lineMarks({ view, paras }: WordRead): Markup[] {
  const names = new Set([...view.wdoc.sheet.byId.values()].flatMap((s) => (s.type === "paragraph" && s.name !== null && !TO_FILL.test(s.name) ? [s.name] : [])));
  const isMark = (words: string): boolean => words.split(" · ").every((w) => names.has(w) || allLooks(w));
  if (paras.some((p) => [...p.said.matchAll(BRACKETS)].some(([, words = ""]) => !isMark(words)))) return [];
  return paras.flatMap((p) => [...(p.body?.text ?? p.said).matchAll(STARTS)].map((m) => ({ kind: "style", words: m[0].trim() })));
}

/** Every such mark of the text, in reading order; none in a text about them. */
export function markupIn(doc: OpenDocument): readonly Markup[] {
  const read = wordRead(doc);
  const { paras } = read;
  return paras.some((p) => aboutMarkup(p.said)) ? [] : lessTimes([...lineMarks(read), ...paras.flatMap((p) => (isCode(p) ? [] : markupOf(p.said, p.cell)))], paras.map((p) => p.said));
}
