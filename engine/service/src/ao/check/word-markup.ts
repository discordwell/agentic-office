// The marks a script's source leaves in the words of a Word file (markup-in.ts). A text that is about such marks, or sets
// them as code, means them.
import type { OpenDocument } from "@agentic-office/contracts";
import { aboutMarkup, markupOf, type Markup } from "./markup-in.ts";
import { wordRead, type TextPara } from "./word-read.ts";

const CODE_STYLE = /code|html|verbatim|source|listing|preformat/iu;
const CODE_FACE = /courier|consol|mono|menlo|monaco|lucida sans typewriter/iu;

/** Whether a paragraph is set as code, by its style or by the face of any of its letters. */
const isCode = (p: TextPara): boolean =>
  CODE_STYLE.test(p.body?.style ?? "") || p.para.pieces.some((x) => x.k === "text" && CODE_FACE.test(x.props.font ?? ""));

/** Every such mark of the text, in reading order; none in a text about them. */
export function markupIn(doc: OpenDocument): Markup[] {
  const { paras } = wordRead(doc);
  return paras.some((p) => aboutMarkup(p.said)) ? [] : paras.flatMap((p) => (isCode(p) ? [] : markupOf(p.said, p.cell)));
}
