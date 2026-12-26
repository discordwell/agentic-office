// The paragraphs whose words a batch replaces: a form's grey guidance an answer is typed over. What such a paragraph
// looks like was the old words' look, which the save may take off the new ones, so a new paragraph beside it does not
// take it for the look of its neighbour (usual.ts).
import type { PartName } from "@agentic-office/types";
import { tokenize, wordRegions } from "./diff.ts";
import { locateTarget, type Context } from "./targets.ts";

const isWord = (t: string): boolean => /[\p{L}\p{N}]/u.test(t);

/** The elements in part `part` of the paragraphs of which a replacement of the batch keeps less than half the words. */
export function rewrittenIn(c: Context, part: PartName): ReadonlySet<number> {
  const out = new Set<number>();
  for (const op of c.batch ?? []) {
    if (op.op !== "replace_text") continue;
    const t = locateTarget(c, op.anchor);
    if (!t.ok || t.value.story.story.part !== part) continue;
    const { source, body } = t.value.block;
    if (source.k !== "p" || body.k !== "text") continue;
    const regions = wordRegions(op.expect, 0, op.replace, false);
    const gone = tokenize(op.expect).filter(
      (w) => isWord(w.text) && regions.some((r) => r.from < w.at + w.text.length && w.at < r.to),
    ).length;
    if (gone * 2 > tokenize(body.text).filter((w) => isWord(w.text)).length) out.add(source.para.at);
  }
  return out;
}

/** Whether the batch deletes paragraph `p` of part `part`, given by its element. */
export const deletes = (c: Context, p: number, part: PartName): boolean =>
  (c.batch ?? []).some(
    (op) =>
      op.op === "delete_blocks" &&
      op.targets.some((x) => {
        const t = locateTarget(c, x.anchor);
        if (!t.ok || t.value.story.story.part !== part) return false;
        const { source } = t.value.block;
        return source.k === "p" && source.para.at === p;
      }),
  );
