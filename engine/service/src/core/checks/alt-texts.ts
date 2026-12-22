// The pictures' half of the construct check: an alt text is no revision, so each block's are compared between base and
// draft, where it shows the same pictures in both, and every difference must be one a live op declared.
import type { DocState } from "@agentic-office/contracts";
import type { AnchorId } from "@agentic-office/types";
import { AnchorMapMismatch, bindAnchors } from "../anchors/bind.ts";
import { picturesOf, type PicturePiece } from "../constructs/alt.ts";
import { viewOf } from "../projection/view.ts";

function picturesShown(state: DocState): Map<AnchorId, readonly PicturePiece[]> {
  const out = new Map<AnchorId, readonly PicturePiece[]>();
  try {
    for (const s of bindAnchors(viewOf(state.doc), state.anchors).stories)
      s.story.blocks.forEach((b, i) => {
        const anchor = s.anchors[i];
        const pictures = picturesOf(b.source);
        if (anchor !== undefined && pictures.length > 0) out.set(anchor, pictures);
      });
  } catch (error) {
    if (!(error instanceof AnchorMapMismatch)) throw error;
  }
  return out;
}

/** The blocks that show the same pictures in both drafts, one of them with other alt text. */
export function altsChanged(base: DocState, draft: DocState): Set<AnchorId> {
  const now = picturesShown(draft);
  const labels = (of: readonly PicturePiece[]): string => JSON.stringify(of.map((p) => p.label));
  const out = new Set<AnchorId>();
  for (const [anchor, had] of picturesShown(base)) {
    const has = now.get(anchor) ?? [];
    if (labels(had) === labels(has) && had.some((p, k) => p.alt !== has[k]?.alt)) out.add(anchor);
  }
  return out;
}
