// The new comments under a new row line of a table the document has: each rides on the row's insert, on the new cell
// paragraph that holds its words, "@r0cK" or "@r0cK.N" as cell-made.ts names the paragraphs of the insert's one row.
// A comment whose words no cell holds is left to diffAttach, which refuses it alone.
import { matchText } from "@agentic-office/contracts/marks";
import type { AnchorId, DocOp } from "@agentic-office/types";
import { readAttach } from "../parse/attach.ts";
import { under } from "./attach.ts";
import { addComment, placeInRow } from "./new-comment.ts";
import type { Entry, Seq } from "./seq.ts";

/** The comments under new row `e`, as operations on its cells' paragraphs; `cells`: each cell's paragraphs' words. */
export function rowComments(
  seq: Seq,
  e: Entry,
  cells: readonly (readonly string[])[],
  sw: ReadonlySet<DocOp["op"]>,
): DocOp[] {
  if (e.line.anchor !== "new" || !sw.has("add_comment")) return [];
  const next = seq.entries[seq.entries.indexOf(e) + 1]?.line.at;
  return seq.attach.flatMap((a) => {
    const fact = readAttach(a.raw);
    if (a.owner !== null || !under(a.at, e.line.at, next) || fact.k !== "new_comment") return [];
    const expect = matchText(fact.quote);
    const place = placeInRow(cells, expect, fact.nth);
    if (place === null) return [];
    seq.carried.add(`${a.at.file}:${a.at.line}`);
    const { cell, para, nth } = place;
    const anchor = (para === 0 ? `@r0c${cell}` : `@r0c${cell}.${para - 1}`) as AnchorId;
    return [addComment(anchor, expect, { nth, text: fact.text })];
  });
}
