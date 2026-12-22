// Which paragraphs a batch of operations moves whole: those it deletes and puts in once with their own runs
// (NewBlock.moved), which are written in the form a move has (core/revisions/write/moves.ts).
import { movesWhole } from "../revisions/write/index.ts";
import type { WDoc } from "../wml/index.ts";
import type { Plan } from "./plan.ts";

/**
 * The paragraphs a batch moves whole, `part|token`, each with a name no move of its part has: deleted by the batch and
 * put in once by it with their own runs (NewBlock.moved). A paragraph with a pending change in it is written as a
 * deletion and an insertion instead.
 */
export function movesOf(wdoc: WDoc, plans: readonly Plan[], floor: number): Map<string, string> {
  const put = plans.flatMap((p) =>
    p.k !== "insert"
      ? []
      : p.blocks.flatMap((b) =>
          b.runs === "own" && b.like !== null && b.text !== "" ? [`${p.part}|${b.like.at}`] : [],
        ),
  );
  const out = new Map<string, string>();
  if (put.length === 0) return out;
  let last = floor;
  for (const p of plans)
    for (const t of p.k === "delete" ? p.targets : []) {
      const [part, at] = [t.target.story.story.part, t.para.at];
      const key = `${part}|${at}`;
      const n = wdoc.stories.find((s) => s.part === part)?.named;
      if (n === undefined || put.filter((x) => x === key).length !== 1) continue;
      if (t.whole === true || t.more !== undefined || !movesWhole(n, at)) continue;
      do last += 1;
      while (n.t.source.includes(`"move${last}"`));
      out.set(key, `move${last}`);
    }
  return out;
}
