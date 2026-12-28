// Lines typed for a place that has none yet, as a new header or footer, a note or a caption, read in the folder's
// notation and made the blocks an insert takes: their words with their marks, links and page fields, and the looks their
// [ ] gives them, each as an operation on the block's own number, "@j".
import type { AnchorId, DocOp, NewBlock } from "@agentic-office/types";
import { tokensMatchText } from "@agentic-office/contracts/marks";
import { copiesOf, madeIn, pageToken } from "./diff/copies.ts";
import { tagOf } from "./diff/block.ts";
import type { BlockLine } from "./diff/line.ts";
import { newLinks } from "./diff/links.ts";
import { newLookOps, readLooks } from "./diff/looks.ts";
import { markSpans } from "./diff/marks.ts";
import { newProblems } from "./diff/new-refusal.ts";
import { inQuotes, type QuoteKinds } from "./diff/quotes.ts";
import type { Entry } from "./diff/seq.ts";
import { readContent } from "./parse/line.ts";

export type TypedLines =
  | { readonly ok: true; readonly blocks: readonly NewBlock[]; readonly formats: readonly DocOp[] }
  | { readonly ok: false; readonly code: string; readonly said: string };

/**
 * `text`: a line a paragraph. `pages`: how many pages the file says it has, where the place takes page fields; else null.
 * `quotes`: those the document's text has.
 */
export function typedLines(text: string, pages: number | null, quotes: QuoteKinds): TypedLines {
  const [blocks, formats]: [NewBlock[], DocOp[]] = [[], []];
  const makes = copiesOf([], true, pages !== null, true);
  for (const [j, typed] of text.split("\n").entries()) {
    const words = pages === null ? typed : typed.replace(/⟦field [^⟦⟧]*⟧/giu, (t) => pageToken(t, pages) ?? t);
    const { content, slip } = readContent(words, false);
    if (slip !== null) return { ok: false, code: slip.code, said: slip.said };
    if (content === null || content.k !== "block" || content.marker !== null || content.label !== null)
      return { ok: false, code: "not_words", said: "Only paragraphs of words go here: no heading, list item, table row or section break." };
    const at = { file: "", line: j + 1 };
    const line: BlockLine = { kind: "block", at, anchor: "new", meta: content.meta, marker: null, label: null, text: inQuotes(content.text, quotes) };
    const [problem] = newProblems(line, makes);
    if (problem !== undefined) return { ok: false, code: problem.code, said: problem.said };
    const e: Entry = { line, base: null, refused: false, moved: false };
    readLooks({ entries: [e] });
    const plain = tokensMatchText(line.text);
    const [marks, links, fields] = [markSpans(line.text), newLinks(line.text), madeIn(makes, plain)];
    blocks.push({
      text: plain,
      ...(marks.length === 0 ? {} : { marks }),
      ...(links.length === 0 ? {} : { links }),
      ...(fields.length === 0 ? {} : { fields }),
    });
    const style = tagOf(content.meta);
    formats.push(...(style === null ? [] : [{ op: "set_style" as const, anchor: `@${j}` as AnchorId, style }]), ...newLookOps(e, j));
  }
  return { ok: true, blocks, formats };
}
