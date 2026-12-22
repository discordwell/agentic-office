// The font and size in the [ ] of a line with no words. They are its paragraph mark's own, which gives an empty
// paragraph its height; a colour or a highlight shows nothing there.
import type { AnchorId, DocOp } from "@agentic-office/types";
import type { RunLook } from "@agentic-office/contracts";
import { plainFace, setBy } from "../render/faces.ts";
import { faceChange } from "./face-change.ts";
import { metaFace } from "./faces.ts";
import type { BlockLine } from "./line.ts";

/** Whether a line has no words: its paragraph is empty. */
export const wordless = (l: BlockLine): boolean =>
  l.text.every((t) => t.t === "text" && t.text.trim() === "");

/** The operation that gives the mark of line `now`, which has no words, the font and size its [ ] names; [] for none. */
export function markOps(a: AnchorId, was: BlockLine, now: BlockLine, style: RunLook): DocOp[] {
  if (!wordless(now)) return [];
  const face = (l: BlockLine): RunLook | undefined => plainFace(setBy(metaFace(l.meta)), style);
  // A line that loses its words has their face in its [ ], which says nothing of its mark's.
  const change = faceChange(wordless(was) ? face(was) : undefined, face(now));
  return change === null ? [] : [{ op: "format_runs", anchor: a, mark: true, ...change }];
}
