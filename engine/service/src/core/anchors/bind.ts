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

const samePlace = (a: Pick<ViewBlock, "scope" | "path">, b: Pick<ViewBlock, "scope" | "path">): boolean =>
  a.scope === b.scope && (a.path === b.path || (a.path.length === b.path.length && a.path.every((x, k) => x === b.path[k])));

/**
 * The entry of `map` for each of `blocks`, undefined for none. A map names the blocks in the order of the draft it was
 * made of, and few of them move, so most are found in turn.
 */
export function entriesAt<E extends Pick<ViewBlock, "scope" | "path">>(entries: readonly E[], blocks: readonly ViewBlock[]): (E | undefined)[] {
  let byPath: ReadonlyMap<string, E> | null = null;
  let next = 0;
  return blocks.map((b) => {
    const k = [next, next + 1].find((x) => entries[x] !== undefined && samePlace(entries[x], b));
    if (k !== undefined) {
      next = k + 1;
      return entries[k];
    }
    byPath ??= new Map(entries.map((e) => [pathKey(e.scope, e.path), e]));
    return byPath.get(pathKey(b.scope, b.path));
  });
}

const bound = new WeakMap<AnchorMap, WeakMap<DocView, BoundDoc>>();

function describe(b: ViewBlock): string {
  return `${b.scope} ${b.kind} at [${b.path.join(", ")}]`;
}

export function bindAnchors(view: DocView, map: AnchorMap): BoundDoc {
  let byView = bound.get(map);
  const hit = byView?.get(view);
  if (hit !== undefined) return hit;
  const entries = entriesAt(map.entries, view.stories.flatMap((s) => s.blocks));
  let nth = 0;
  const at = new Map<AnchorId, { story: number; block: number }>();
  const stories = view.stories.map((story, s): BoundStory => {
    const anchors = story.blocks.map((b, i) => {
      const anchor = entries[nth++]?.anchor;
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
