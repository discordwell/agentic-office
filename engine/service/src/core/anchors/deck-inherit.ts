// Inheriting a deck's anchors across a batch. Each operation declares the units it moved, made and removed, so
// inheritance is exact: a moved unit keeps its anchor wherever it lands, on this slide or another; a made unit takes
// its anchor at its declared place; a removed unit retires with every unit under it; every other unit keeps its
// anchor, and paths follow from the tree. A bullet group's anchor rides on a paragraph of its group: when that
// paragraph leaves, the anchor moves to the next paragraph of the body, else the one before, else it retires, unless
// the batch moves it itself. Moves apply first, then made units, new slides and removals, then group moves.
import type {
  AnchorId,
  AnchorMap,
  DeckAnchorEntry,
  DeckNodeKind,
  DraftRev,
  OpId,
  RetiredAnchor,
  SlideKey,
} from "@agentic-office/types";
import { AnchorMapMismatch } from "./bind.ts";

/** Where a unit lands, against an anchored unit of the tree after the edits before it. */
export type DeckPlace =
  | { readonly after: AnchorId }
  | { readonly before: AnchorId }
  | { readonly firstIn: AnchorId }
  | { readonly lastIn: AnchorId };
/** A bullet group's place: the paragraph of its group it rides on. */
export type GroupPlace = { readonly group: AnchorId };

export interface DeckAnchorEdits {
  readonly moved: readonly {
    readonly op: OpId;
    readonly anchor: AnchorId;
    readonly to: DeckPlace | GroupPlace;
  }[];
  /** In list order: a later unit may be placed against an earlier one. */
  readonly made: readonly {
    readonly op: OpId;
    readonly anchor: AnchorId;
    readonly kind: Exclude<DeckNodeKind, "slide" | "notes">;
    readonly to: DeckPlace | GroupPlace;
  }[];
  /** A new slide's every entry, as mintSlideForOp gives them. */
  readonly slides: readonly { readonly op: OpId; readonly entries: readonly DeckAnchorEntry[] }[];
  readonly removed: readonly { readonly op: OpId; readonly anchor: AnchorId }[];
}

interface Node {
  entry: DeckAnchorEntry | null;
  readonly children: Node[];
  parent: Node | null;
  /** The bullet groups that ride on this paragraph. */
  readonly tags: DeckAnchorEntry[];
  /** A slide's notes unit. */
  notes: Node | null;
}

const node = (entry: DeckAnchorEntry | null, parent: Node | null): Node => ({
  entry,
  children: [],
  parent,
  tags: [],
  notes: null,
});

function comparePaths(a: readonly number[], b: readonly number[]): number {
  for (let i = 0; i < Math.min(a.length, b.length); i++) {
    const d = (a[i] ?? 0) - (b[i] ?? 0);
    if (d !== 0) return d;
  }
  return a.length - b.length;
}

/** One slide's tree from its entries; a prefix no entry holds, such as a table row, is a node with no entry. */
function slideTree(entries: readonly DeckAnchorEntry[], key: SlideKey): Node {
  const own = entries.find((e) => e.kind === "slide");
  if (own === undefined)
    throw new AnchorMapMismatch(`slide ${key} has entries and no slide anchor`);
  const root = node(own, null);
  const byPath = new Map<string, Node>([["", root]]);
  const at = (path: readonly number[]): Node => {
    const k = path.join(".");
    const hit = byPath.get(k);
    if (hit !== undefined) return hit;
    if (path[0] === -1 && path.length === 1) {
      root.notes ??= node(null, root);
      byPath.set(k, root.notes);
      return root.notes;
    }
    const up = at(path.slice(0, -1));
    const n = node(null, up);
    up.children.push(n);
    byPath.set(k, n);
    return n;
  };
  const sorted = entries
    .filter((e) => e.kind !== "slide" && e.kind !== "bullet_group")
    .sort((a, b) => comparePaths(a.path, b.path));
  for (const e of sorted) {
    const n = at(e.path);
    if (n.entry !== null) throw new AnchorMapMismatch(`two anchors at [${e.path.join(", ")}]`);
    n.entry = e;
  }
  for (const e of entries) if (e.kind === "bullet_group") at(e.path).tags.push(e);
  return root;
}

function* walk(n: Node): Generator<Node> {
  for (const c of [...n.children, ...(n.notes === null ? [] : [n.notes])]) {
    yield c;
    yield* walk(c);
  }
}

class Tree {
  readonly roots = new Map<SlideKey, Node>();
  readonly byAnchor = new Map<AnchorId, Node>();
  readonly tagHost = new Map<AnchorId, Node | null>();
  readonly retired: RetiredAnchor[];
  readonly inDraft: DraftRev;

  constructor(parent: AnchorMap<DeckAnchorEntry>, inDraft: DraftRev) {
    this.inDraft = inDraft;
    this.retired = [...parent.retired];
    const bySlide = new Map<SlideKey, DeckAnchorEntry[]>();
    for (const e of parent.entries) bySlide.set(e.slide, [...(bySlide.get(e.slide) ?? []), e]);
    for (const [key, es] of bySlide) this.addRoot(key, slideTree(es, key));
  }

  addRoot(key: SlideKey, root: Node): void {
    if (this.roots.has(key)) throw new AnchorMapMismatch(`slide ${key} is in the map twice`);
    this.roots.set(key, root);
    for (const n of [root, ...walk(root)]) this.index(n);
  }

  index(n: Node): void {
    if (n.entry !== null) {
      if (this.byAnchor.has(n.entry.anchor) || this.tagHost.has(n.entry.anchor))
        throw new AnchorMapMismatch(`{${n.entry.anchor}} is in the map twice`);
      this.byAnchor.set(n.entry.anchor, n);
    }
    for (const t of n.tags) this.tagHost.set(t.anchor, n);
  }

  find(anchor: AnchorId): Node {
    const n = this.byAnchor.get(anchor);
    if (n === undefined)
      throw new AnchorMapMismatch(`the batch names {${anchor}}, which the map does not hold`);
    return n;
  }

  detach(n: Node): void {
    const up = n.parent;
    if (up === null) throw new AnchorMapMismatch("a slide cannot move into another unit");
    if (up.notes === n) throw new AnchorMapMismatch("a slide's notes unit cannot move");
    up.children.splice(up.children.indexOf(n), 1);
    n.parent = null;
  }

  place(n: Node, to: DeckPlace): void {
    if ("after" in to || "before" in to) {
      const sib = this.find("after" in to ? to.after : to.before);
      const up = sib.parent;
      if (up === null || up.notes === sib)
        throw new AnchorMapMismatch(`nothing can sit beside the ${sib.entry?.kind ?? "unit"}`);
      up.children.splice(up.children.indexOf(sib) + ("after" in to ? 1 : 0), 0, n);
      n.parent = up;
      return;
    }
    const into = this.find("firstIn" in to ? to.firstIn : to.lastIn);
    for (let a: Node | null = into; a !== null; a = a.parent)
      if (a === n) throw new AnchorMapMismatch("a unit cannot move into itself");
    if ("firstIn" in to) into.children.unshift(n);
    else into.children.push(n);
    n.parent = into;
  }

  /** The tags on a paragraph that leaves its body: each to a neighbour that stays, or retired by `op`. */
  rehome(n: Node, op: OpId, explicit: ReadonlySet<AnchorId>): void {
    if (n.tags.length === 0) return;
    const sibs = n.parent?.children ?? [];
    const i = sibs.indexOf(n);
    const next = sibs[i + 1] ?? sibs[i - 1] ?? null;
    for (const t of n.tags.splice(0)) {
      if (explicit.has(t.anchor)) this.tagHost.set(t.anchor, null);
      else if (next !== null) {
        next.tags.push(t);
        this.tagHost.set(t.anchor, next);
      } else this.retire(t.anchor, op);
    }
  }

  retire(anchor: AnchorId, op: OpId): void {
    this.byAnchor.delete(anchor);
    this.tagHost.delete(anchor);
    this.retired.push({ anchor, byOp: op, inDraft: this.inDraft });
  }

  remove(n: Node, op: OpId, explicit: ReadonlySet<AnchorId>): void {
    this.rehome(n, op, explicit);
    if (n.parent === null) {
      const key = n.entry?.slide;
      if (key !== undefined) this.roots.delete(key);
    } else this.detach(n);
    for (const x of [n, ...walk(n)]) {
      if (x.entry !== null) this.retire(x.entry.anchor, op);
      for (const t of x.tags.splice(0))
        if (explicit.has(t.anchor)) this.tagHost.set(t.anchor, null);
        else this.retire(t.anchor, op);
    }
  }

  entries(): DeckAnchorEntry[] {
    const out: DeckAnchorEntry[] = [];
    const emit = (n: Node, slide: SlideKey, path: readonly number[]): void => {
      if (n.entry !== null) out.push({ ...n.entry, slide, path });
      for (const t of n.tags) out.push({ ...t, slide, path });
      n.children.forEach((c, i) => emit(c, slide, [...path, i]));
      if (n.notes !== null) emit(n.notes, slide, [-1]);
    };
    for (const [key, root] of this.roots) emit(root, key, []);
    return out;
  }
}

const isGroupPlace = (to: DeckPlace | GroupPlace): to is GroupPlace => "group" in to;

type Made = DeckAnchorEdits["made"][number];
interface MadeGroup {
  readonly entry: DeckAnchorEntry;
  readonly host: AnchorId;
}

/** Each made unit in its place; a made bullet group waits for the end, when its paragraph stands where it will. */
function placeMade(t: Tree, made: readonly Made[]): MadeGroup[] {
  const groups: MadeGroup[] = [];
  for (const m of made) {
    const entry: DeckAnchorEntry = {
      format: "pptx",
      anchor: m.anchor,
      kind: m.kind,
      slide: 0 as SlideKey,
      path: [],
    };
    if (t.byAnchor.has(m.anchor) || t.tagHost.has(m.anchor))
      throw new AnchorMapMismatch(`made {${m.anchor}} is already in the map`);
    if (isGroupPlace(m.to)) groups.push({ entry, host: m.to.group });
    else {
      const n = node(entry, null);
      t.place(n, m.to);
      t.index(n);
    }
  }
  return groups;
}

function removeAll(
  t: Tree,
  removed: DeckAnchorEdits["removed"],
  explicit: ReadonlySet<AnchorId>,
): void {
  for (const r of removed) {
    const n = t.byAnchor.get(r.anchor);
    if (n !== undefined) {
      t.remove(n, r.op, explicit);
      continue;
    }
    if (!t.tagHost.has(r.anchor))
      throw new AnchorMapMismatch(`the batch removes {${r.anchor}}, which the map does not hold`);
    const host = t.tagHost.get(r.anchor);
    host?.tags.splice(
      host.tags.findIndex((x) => x.anchor === r.anchor),
      1,
    );
    t.retire(r.anchor, r.op);
  }
}

function retag(t: Tree, anchor: AnchorId, entry: DeckAnchorEntry, host: AnchorId): void {
  const to = t.find(host);
  to.tags.push(entry);
  t.tagHost.set(anchor, to);
}

/** The groups the batch moves, last, unless the batch also removed them. */
function moveGroups(
  t: Tree,
  parent: AnchorMap<DeckAnchorEntry>,
  moved: DeckAnchorEdits["moved"],
): void {
  const gone = new Set(t.retired.map((r) => r.anchor));
  for (const m of moved) {
    if (!isGroupPlace(m.to) || gone.has(m.anchor)) continue;
    if (!t.tagHost.has(m.anchor))
      throw new AnchorMapMismatch(
        `the batch moves group {${m.anchor}}, which the map does not hold`,
      );
    const from = t.tagHost.get(m.anchor) ?? null;
    const i = from?.tags.findIndex((x) => x.anchor === m.anchor) ?? -1;
    const entry = i < 0 ? undefined : from?.tags.splice(i, 1)[0];
    const old = entry ?? parent.entries.find((e) => e.anchor === m.anchor);
    if (old === undefined) throw new AnchorMapMismatch(`group {${m.anchor}} is not in the map`);
    retag(t, m.anchor, old, m.to.group);
  }
}

/** The anchor map after a batch with these edits, in draft `inDraft`. A place the map cannot hold is a core fault. */
export function inheritDeckAnchors(
  parent: AnchorMap<DeckAnchorEntry>,
  edits: DeckAnchorEdits,
  inDraft: DraftRev,
): AnchorMap<DeckAnchorEntry> {
  const t = new Tree(parent, inDraft);
  const explicit = new Set([
    ...edits.moved.filter((m) => isGroupPlace(m.to)).map((m) => m.anchor),
    ...edits.removed.map((r) => r.anchor).filter((a) => t.tagHost.has(a)),
  ]);
  for (const m of edits.moved) {
    if (isGroupPlace(m.to)) continue;
    const n = t.find(m.anchor);
    t.rehome(n, m.op, explicit);
    t.detach(n);
    t.place(n, m.to);
  }
  const groups = placeMade(t, edits.made);
  for (const s of edits.slides) {
    const key = s.entries.find((e) => e.kind === "slide")?.slide;
    if (key === undefined)
      throw new AnchorMapMismatch("a new slide's entries hold no slide anchor");
    t.addRoot(key, slideTree(s.entries, key));
  }
  removeAll(t, edits.removed, explicit);
  moveGroups(t, parent, edits.moved);
  for (const g of groups) retag(t, g.entry.anchor, g.entry, g.host);
  for (const [anchor, host] of t.tagHost)
    if (host === null) throw new AnchorMapMismatch(`group {${anchor}} lost its paragraph`);
  return { entries: t.entries(), retired: t.retired };
}
