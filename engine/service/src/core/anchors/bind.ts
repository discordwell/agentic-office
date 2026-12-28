// Binding an anchor map to a document's view: each block a reader sees takes the anchor of the entry at its scope
// and logical path. A DocState whose map does not fit its document is a core fault, and binding says so.
import type { AnchorId, AnchorMap } from "@agentic-office/types";
import { keptWith } from "../kept.ts";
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
  const out: (E | undefined)[] = [];
  for (const b of blocks) {
    const [e, after] = [entries[next], entries[next + 1]];
    if (e !== undefined && samePlace(e, b)) {
      out.push(e);
      next++;
    } else if (after !== undefined && samePlace(after, b)) {
      out.push(after);
      next += 2;
    } else {
      byPath ??= new Map(entries.map((x) => [pathKey(x.scope, x.path), x]));
      out.push(byPath.get(pathKey(b.scope, b.path)));
    }
  }
  return out;
}

/** By the view and its blocks' anchors, whatever map gives them: what is worked out of it serves each session on the file. */
const boundBy = keptWith<BoundDoc>();

function boundIn(view: DocView, all: readonly AnchorId[]): BoundDoc {
  const at = new Map<AnchorId, { story: number; block: number }>();
  let from = 0;
  const stories = view.stories.map((story, s): BoundStory => {
    const anchors = all.slice(from, from + story.blocks.length);
    from += story.blocks.length;
    anchors.forEach((anchor, i) => {
      if (at.has(anchor)) throw new AnchorMapMismatch(`anchor ${anchor} names two blocks`);
      at.set(anchor, { story: s, block: i });
    });
    return { story, anchors };
  });
  return { view, stories, at };
}

const bound = new WeakMap<AnchorMap, WeakMap<DocView, BoundDoc>>();

function describe(b: ViewBlock): string {
  return `${b.scope} ${b.kind} at [${b.path.join(", ")}]`;
}

export function bindAnchors(view: DocView, map: AnchorMap): BoundDoc {
  let byView = bound.get(map);
  const hit = byView?.get(view);
  if (hit !== undefined) return hit;
  const blocks = view.stories.flatMap((s) => s.blocks);
  const anchors = entriesAt(map.entries, blocks).map((e, i) => {
    if (e === undefined) throw new AnchorMapMismatch(`no anchor for the ${describe(blocks[i] as ViewBlock)}`);
    return e.anchor;
  });
  const out = boundBy(view, anchors, () => boundIn(view, anchors));
  if (byView === undefined) {
    byView = new WeakMap();
    bound.set(map, byView);
  }
  byView.set(view, out);
  return out;
}
