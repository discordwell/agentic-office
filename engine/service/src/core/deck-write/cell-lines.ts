// insert_paragraphs with where "all": a table cell's paragraphs become the op's, in its order. One that `keep` names, by
// its number in the cell, stays as it is; the others the cell had go, and each new one is made beside the paragraph it
// follows, or before the first that stays, in that one's look, as a line typed there is.
import type { RefusalReason } from "@agentic-office/contracts";
import type { InsertParagraphs, NewParagraph, OpId } from "@agentic-office/types";
import { deleteParagraphs } from "./delete.ts";
import { holdsRun, mismatch } from "./expect.ts";
import { insertAt, type Where } from "./insert.ts";
import { wrongUnit } from "./target.ts";
import { textAt, unitAt } from "./units.ts";
import type { DeckWork } from "./work.ts";

const wrongKeep = (index: number, j: number, count: number): RefusalReason => ({
  code: "invalid_input",
  issues: [
    {
      path: `ops[${index}].paragraphs[${j}].keep`,
      problem: "no paragraph of the cell after the one kept before it",
      expected: `1 to ${count}, each once and in the cell's order`,
      didYouMean: null,
    },
  ],
});

export function planCellLines(
  w: DeckWork,
  op: InsertParagraphs,
  index: number,
  id: OpId,
): RefusalReason | null {
  const r = unitAt(w.bound, op.anchor);
  if (!r.ok) return r.reason;
  const u = r.value;
  if (u.kind !== "cell") return wrongUnit(u, 'a table cell, for "all"', null);
  const loc = u.body;
  const count = loc.body.paragraphs.length;
  // The new paragraphs that follow each kept one, by its index; -1 for those above the first.
  const runs = new Map<number, NewParagraph[]>([[-1, []]]);
  let last = -1;
  for (const [j, np] of op.paragraphs.entries()) {
    if (np.keep === undefined) {
      runs.get(last)?.push(np);
      continue;
    }
    const k = np.keep - 1;
    if (k <= last || k >= count) return wrongKeep(index, j, count);
    const text = textAt(loc, k);
    if (!holdsRun(text, np.text)) return mismatch(w.bound, op.anchor, np.text, text);
    runs.set(k, []);
    last = k;
  }
  const [, first] = [...runs.keys()];
  const gone = loc.body.paragraphs.flatMap((_, k) => (runs.has(k) ? [] : [k]));
  for (const [k, made] of runs) {
    if (made.length === 0) continue;
    const where: Where = k >= 0 ? { after: k } : first === undefined ? "start" : { before: first };
    const why = insertAt(w, loc, where, made, index, id);
    if (why !== null) return why;
  }
  // With none kept in an empty cell the first insert has taken the empty lines' place already.
  const left = gone.filter((k) => w.body(loc).at(k).gone === null);
  return deleteParagraphs(w, loc, left, index, id, op.anchor);
}
