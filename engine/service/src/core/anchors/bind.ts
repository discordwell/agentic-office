// Binding an anchor map to a document's view: each block a reader sees takes the anchor of the entry at its scope
// and logical path. A DocState whose map does not fit its document is a core fault, and binding says so.
import type { AnchorId, AnchorMap } from "@agentic-office/types";
import { pathKey, type DocView, type StoryView, type ViewBlock } from "../projection/model.ts";

export interface BoundStory {
  readonly story: StoryView;
  /** By the index of each block in story.blocks. */
  readonly anchors: readonly AnchorId[];
}
export interface BoundDoc {
  readonly view: DocView;
  readonly stories: readonly BoundStory[];
  /** Where each anchor is: its story's index in stories and its block's index in that story. */
  readonly at: ReadonlyMap<AnchorId, { readonly story: number; readonly block: number }>;
}

/** The document's view and the map do not fit: a block has no anchor, or two blocks share one. */
export class AnchorMapMismatch extends Error {
  override readonly name: string = "AnchorMapMismatch";
}

const bound = new WeakMap<AnchorMap, WeakMap<DocView, BoundDoc>>();

function describe(b: ViewBlock): string {
  return `${b.scope} ${b.kind} at [${b.path.join(", ")}]`;
}

export function bindAnchors(view: DocView, map: AnchorMap): BoundDoc {
  let byView = bound.get(map);
  const hit = byView?.get(view);
  if (hit !== undefined) return hit;
  const byPath = new Map(map.entries.map((e) => [pathKey(e.scope, e.path), e.anchor]));
  const at = new Map<AnchorId, { story: number; block: number }>();
  const stories = view.stories.map((story, s): BoundStory => {
    const anchors = story.blocks.map((b, i) => {
      const anchor = byPath.get(pathKey(b.scope, b.path));
      if (anchor === undefined) throw new AnchorMapMismatch(`no anchor for the ${describe(b)}`);
      if (at.has(anchor)) throw new AnchorMapMismatch(`anchor ${anchor} names two blocks`);
      at.set(anchor, { story: s, block: i });
      return anchor;
    });
    return { story, anchors };
  });
  const out: BoundDoc = { view, stories, at };
  if (byView === undefined) {
    byView = new WeakMap();
    bound.set(map, byView);
  }
  byView.set(view, out);
  return out;
}
