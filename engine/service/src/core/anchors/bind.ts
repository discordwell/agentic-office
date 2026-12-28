// Binding an anchor map to a document's view: each block a reader sees takes the anchor of the entry at its scope
// and logical path. A DocState whose map does not fit its document is a core fault, and binding says so.
import type { AnchorId, AnchorMap } from "@agentic-office/types";
import { partAt } from "../kept.ts";
import { pathKey, type DocView, type StoryView, type ViewBlock } from "../projection/model.ts";
import { earlier, type XmlTokens } from "../xml/index.ts";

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

function samePlace(a: Pick<ViewBlock, "scope" | "path">, b: Pick<ViewBlock, "scope" | "path">): boolean {
  const x = a.path;
  const y = b.path;
  if (a.scope !== b.scope || x.length !== y.length) return false;
  if (x !== y) for (let k = 0; k < x.length; k++) if (x[k] !== y[k]) return false;
  return true;
}

/**
 * The entry of `map` for each of `blocks`, undefined for none. A map names the blocks in the order of the draft it was
 * made of, and few of them move, so most are found in turn.
 */
export function entriesAt<E extends Pick<ViewBlock, "scope" | "path">>(entries: readonly E[], blocks: readonly ViewBlock[]): (E | undefined)[] {
  let byPath: ReadonlyMap<string, E> | null = null;
  let next = 0;
  const out: (E | undefined)[] = [];
  for (const b of blocks) {
    const e = entries[next];
    const after = entries[next + 1];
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

/** By the view, what was last bound of it: another map that gives its blocks the same anchors binds the same. */
const BY_VIEW = new WeakMap<DocView, BoundDoc>();

/** By the tokens of a document's main part, what was last bound of it. */
const LAST = new WeakMap<XmlTokens, WeakRef<BoundDoc>>();
/** By what was bound, the map it was bound by. */
const MAPS = new WeakMap<BoundDoc, WeakRef<AnchorMap>>();

function lastBound(view: DocView): BoundDoc | undefined {
  const t = view.wdoc.stories[0]?.named.t;
  return t === undefined ? undefined : (LAST.get(t)?.deref() ?? earlier(t, (was) => LAST.get(was)?.deref())?.was);
}

/** Whether two views have as many blocks, each of the one at the place of the other's: a map gives them the same anchors. */
const standAlike = (a: DocView, b: DocView): boolean =>
  a.stories.length === b.stories.length &&
  a.stories.every(({ blocks }, k) => {
    const others = b.stories[k]?.blocks ?? [];
    if (blocks.length !== others.length) return false;
    for (let i = partAt(blocks, others); i < blocks.length; i = partAt(blocks, others, i + 1)) if (!samePlace(blocks[i] as ViewBlock, others[i] as ViewBlock)) return false;
    return true;
  });

/** The anchors that a map gives the blocks of a view, story by story. */
function anchorsBy(map: AnchorMap, view: DocView, last: BoundDoc | undefined): readonly (readonly AnchorId[])[] {
  if (last !== undefined && MAPS.get(last)?.deref() === map && standAlike(view, last.view)) return last.stories.map((s) => s.anchors);
  const blocks = view.stories.flatMap((s) => s.blocks);
  const all = entriesAt(map.entries, blocks).map((e, i) => {
    if (e === undefined) throw new AnchorMapMismatch(`no anchor for the ${describe(blocks[i] as ViewBlock)}`);
    return e.anchor;
  });
  let from = 0;
  return view.stories.map((story, s) => {
    const own = all.slice(from, from + story.blocks.length);
    from += story.blocks.length;
    return sameList(last?.stories[s]?.anchors, own);
  });
}

function boundIn(view: DocView, all: readonly (readonly AnchorId[])[], last: BoundDoc | undefined): BoundDoc {
  const had = BY_VIEW.get(view);
  if (had?.stories.every((s, k) => s.anchors === all[k] || s.anchors.every((a, i) => a === all[k]?.[i])) === true) return had;
  const stories = view.stories.map((story, k): BoundStory => ({ story, anchors: all[k] ?? [] }));
  return { view, stories, at: (last === undefined ? null : placesAfter(last, stories)) ?? placesIn(stories) };
}

/** `now`, as `was` where the two are alike, and else each anchor as the very string that stands at its place in `was`. */
function sameList(was: readonly AnchorId[] | undefined, now: readonly AnchorId[]): readonly AnchorId[] {
  if (was === undefined) return now;
  if (was.length === now.length && partAt(now, was) === now.length) return was;
  return now.map((a, i) => (a === was[i] ? was[i] : a));
}

function placesIn(stories: readonly BoundStory[]): BoundDoc["at"] {
  const at = new Map<AnchorId, { story: number; block: number }>();
  stories.forEach(({ anchors }, story) =>
    anchors.forEach((anchor, block) => {
      if (at.has(anchor)) throw new AnchorMapMismatch(`anchor ${anchor} names two blocks`);
      at.set(anchor, { story, block });
    }),
  );
  return at;
}

/** So many blocks of another anchor than an earlier draft's are set right among its places; for more, all are set anew. */
const FEW = 1_000;

/** Where each anchor is, by where it was in an earlier draft of as many blocks; null where that says too little. */
function placesAfter(last: BoundDoc, stories: readonly BoundStory[]): BoundDoc["at"] | null {
  if (last.stories.length !== stories.length || stories.some((s, k) => s.anchors.length !== last.stories[k]?.anchors.length)) return null;
  const other: { readonly was: AnchorId; readonly now: AnchorId; readonly story: number; readonly block: number }[] = [];
  for (const [story, { anchors }] of stories.entries()) {
    const had = last.stories[story]?.anchors ?? [];
    if (had !== anchors) anchors.forEach((now, block) => had[block] !== now && other.push({ was: had[block] as AnchorId, now, story, block }));
  }
  if (other.length === 0) return last.at;
  if (other.length > FEW) return null;
  const at = new Map(last.at);
  for (const { was } of other) at.delete(was);
  for (const { now, story, block } of other) {
    if (at.has(now)) return null;
    at.set(now, { story, block });
  }
  return at;
}

const bound = new WeakMap<AnchorMap, WeakMap<DocView, BoundDoc>>();

function describe(b: ViewBlock): string {
  return `${b.scope} ${b.kind} at [${b.path.join(", ")}]`;
}

export function bindAnchors(view: DocView, map: AnchorMap): BoundDoc {
  let byView = bound.get(map);
  const hit = byView?.get(view);
  if (hit !== undefined) return hit;
  const last = lastBound(view);
  const out = boundIn(view, anchorsBy(map, view, last), last);
  const t = view.wdoc.stories[0]?.named.t;
  BY_VIEW.set(view, out);
  MAPS.set(out, new WeakRef(map));
  if (t !== undefined) LAST.set(t, new WeakRef(out));
  if (byView === undefined) {
    byView = new WeakMap();
    bound.set(map, byView);
  }
  byView.set(view, out);
  return out;
}

/** What `said` holds of each block of a draft, story by story, by the block's anchor. */
export class ByAnchor<T> implements ReadonlyMap<AnchorId, T> {
  readonly bound: BoundDoc;
  readonly #said: readonly (readonly T[])[];

  constructor(bound: BoundDoc, said: readonly (readonly T[])[]) {
    this.bound = bound;
    this.#said = said;
  }

  get(anchor: AnchorId): T | undefined {
    const at = this.bound.at.get(anchor);
    return at === undefined ? undefined : this.#said[at.story]?.[at.block];
  }
  has(anchor: AnchorId): boolean {
    return this.bound.at.has(anchor);
  }
  get size(): number {
    return this.bound.at.size;
  }
  *entries(): MapIterator<[AnchorId, T]> {
    for (const [k, { anchors }] of this.bound.stories.entries()) for (const [i, anchor] of anchors.entries()) yield [anchor, this.#said[k]?.[i] as T];
  }
  [Symbol.iterator](): MapIterator<[AnchorId, T]> {
    return this.entries();
  }
  *keys(): MapIterator<AnchorId> {
    for (const { anchors } of this.bound.stories) yield* anchors;
  }
  *values(): MapIterator<T> {
    for (const said of this.#said) yield* said;
  }
  forEach(each: (value: T, anchor: AnchorId, map: ReadonlyMap<AnchorId, T>) => void): void {
    for (const [anchor, value] of this) each(value, anchor, this);
  }

  /**
   * Each block that `later` says something else of, or the same in another object: this draft's in their order, then those
   * that `later` alone has, in theirs.
   */
  against(later: ByAnchor<T>): (readonly [AnchorId, T | undefined, T | undefined])[] {
    const out: (readonly [AnchorId, T | undefined, T | undefined])[] = [];
    const [was, now] = [this.bound.stories, later.bound.stories];
    was.forEach(({ anchors }, k) => {
      const [beside, said, says] = [now[k]?.anchors ?? [], this.#said[k] ?? [], later.#said[k] ?? []];
      for (let i = alikeTo(anchors, beside, said, says, 0); i < anchors.length; i = alikeTo(anchors, beside, said, says, i + 1)) {
        const anchor = anchors[i] as AnchorId;
        const b = beside[i] === anchor ? says[i] : later.get(anchor);
        if (said[i] !== b) out.push([anchor, said[i], b]);
      }
    });
    now.forEach(({ anchors }, k) => {
      const [beside, says] = [was[k]?.anchors ?? [], later.#said[k] ?? []];
      for (let i = alikeTo(anchors, beside, NOTHING, NOTHING, 0); i < anchors.length; i = alikeTo(anchors, beside, NOTHING, NOTHING, i + 1)) {
        const anchor = anchors[i] as AnchorId;
        if (!this.has(anchor)) out.push([anchor, undefined, says[i]]);
      }
    });
    return out;
  }
}

const NOTHING: readonly never[] = [];
/** The first place from `i` on where two lists of anchors, or what is said beside them, part; the end of the first for none. */
function alikeTo(a: readonly AnchorId[], b: readonly AnchorId[], x: readonly unknown[], y: readonly unknown[], i: number): number {
  if (x === y && a === b) return a.length;
  while (i < a.length && a[i] === b[i] && x[i] === y[i]) i++;
  return i;
}

/** Those of the anchors that name a block of a draft, each once, in the order of its blocks. */
export const inOrder = ({ at }: BoundDoc, anchors: Iterable<AnchorId>): AnchorId[] =>
  [...new Set(anchors)]
    .flatMap((anchor) => {
      const place = at.get(anchor);
      return place === undefined ? [] : [{ anchor, ...place }];
    })
    .sort((a, b) => a.story - b.story || a.block - b.block)
    .map((x) => x.anchor);

/** Each block of a draft by its anchor. */
export const blocksOf = (bound: BoundDoc): ByAnchor<ViewBlock> => new ByAnchor(bound, bound.stories.map((s) => s.story.blocks));
