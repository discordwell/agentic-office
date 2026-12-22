// Which paragraph a floating object's line stands under: the one that holds the object, where that shows words. A
// paragraph that shows only the object has no line, and the object's own stands for it.
import type { ProjectedBlock } from "@agentic-office/contracts";
import type { AnchorId } from "@agentic-office/types";
import type { ViewBlock } from "../../../core/index.ts";

/** Each object of a story by its paragraph, both by their anchors. `shown`: the blocks as the core views them, each `blocks`' own. */
export function standsOnOf(
  blocks: readonly ProjectedBlock[],
  shown: readonly ViewBlock[],
): [AnchorId, AnchorId][] {
  const at = (path: readonly number[]): string => path.join();
  const paragraphs = new Map(
    blocks.flatMap((b, i) => (shown[i]?.source.k === "p" ? [[at(shown[i].path), b.anchor]] : [])),
  );
  // An object's path is its paragraph's and its place in it.
  return blocks.flatMap((b, i) => {
    const v = shown[i];
    const on = v?.source.k === "object" ? paragraphs.get(at(v.path.slice(0, -1))) : undefined;
    return on === undefined ? [] : [[b.anchor, on]];
  });
}
