// Inheriting anchors across a batch. The core knows what each operation did, so inheritance is exact: a deleted
// block's anchor retires with every block under it, an inserted block takes its place after the block the effect
// names or first in the block it goes into (a table's row, a row's cell, a cell's paragraph), and every other block
// keeps its anchor. Paths are logical (core/projection/model.ts), so a tracked and a direct delete move later paths
// alike, and the new paths follow from the effect alone. A header or footer story's scope is its number among the
// parts the sections name, so a write that names a new part, or names one no more, can renumber them: each entry
// follows its part (StoryParts).
import type { OpEffect } from "@agentic-office/contracts";
import type {
  AnchorEntry,
  AnchorId,
  AnchorMap,
  BlockKind,
  BlockPath,
  DraftRev,
  OpId,
  PartName,
  PdfAnchorEntry,
  RetiredAnchor,
  StoryScope,
} from "@agentic-office/types";
import { AnchorMapMismatch } from "./bind.ts";
import { issuedBy } from "./mint.ts";

interface Node {
  readonly entry: AnchorEntry | null;
  readonly children: Node[];
}

const TEXT_KINDS = new Set(["heading", "paragraph", "list_item"]);

function comparePaths(a: BlockPath, b: BlockPath): number {
  for (let i = 0; i < Math.min(a.length, b.length); i++) {
    const d = (a[i] ?? 0) - (b[i] ?? 0);
    if (d !== 0) return d;
  }
  return a.length - b.length;
}

/** The tree of one story. A prefix no entry holds, such as a cell, is a node without an entry. */
function treeOf(entries: readonly AnchorEntry[]): { root: Node; parent: Map<Node, Node> } {
  const root: Node = { entry: null, children: [] };
  const parent = new Map<Node, Node>();
  const byPath = new Map<string, Node>([["", root]]);
  const nodeAt = (path: BlockPath): Node => {
    const key = path.join(".");
    const hit = byPath.get(key);
    if (hit !== undefined) return hit;
    const up = nodeAt(path.slice(0, -1));
    const node: Node = { entry: null, children: [] };
    up.children.push(node);
    parent.set(node, up);
    byPath.set(key, node);
    return node;
  };
  // In path order a parent comes before its children, so no entry's own path was made for a child first.
  for (const e of [...entries].sort((a, b) => comparePaths(a.path, b.path))) {
    const key = e.path.join(".");
    if (byPath.has(key)) continue;
    const up = nodeAt(e.path.slice(0, -1));
    const node: Node = { entry: e, children: [] };
    up.children.push(node);
    parent.set(node, up);
    byPath.set(key, node);
  }
  return { root, parent };
}

function* walk(node: Node): Generator<Node> {
  for (const c of node.children) {
    yield c;
    yield* walk(c);
  }
}

function rebuild(node: Node, prefix: BlockPath, out: AnchorEntry[]): void {
  node.children.forEach((c, i) => {
    const path = [...prefix, i];
    if (c.entry !== null) out.push({ ...c.entry, path });
    rebuild(c, path, out);
  });
}

interface StoryTree {
  readonly root: Node;
  readonly parent: Map<Node, Node>;
}

/** Each header and footer story's part by its scope before a write, and each part's scope after it. */
export interface StoryParts {
  readonly before: ReadonlyMap<StoryScope, PartName>;
  readonly after: ReadonlyMap<PartName, StoryScope>;
}

/** The scope an entry's story has after the write; a part no section names any more keeps a key of its own. */
function follow(scope: StoryScope, parts: StoryParts | undefined): StoryScope {
  const part = parts?.before.get(scope);
  if (part === undefined) return scope;
  return parts?.after.get(part) ?? (`gone ${scope}` as StoryScope);
}

/** Each copy's story: its source's entries path for path, under the copy's anchors and its part's scope. */
function placeCopies(
  trees: Map<StoryScope, StoryTree>,
  find: Find,
  copies: OpEffect["copied"],
  parts: StoryParts | undefined,
): void {
  for (const c of copies ?? []) {
    const scope = parts?.after.get(c.part);
    if (scope === undefined || trees.has(scope))
      throw new AnchorMapMismatch(`the copy in ${c.part} is no new story`);
    const entries = c.from.map((from, i): AnchorEntry => {
      const source = find(from)?.node.entry;
      const anchor = c.anchors[i];
      if (source === undefined || source === null || anchor === undefined)
        throw new AnchorMapMismatch(
          `the copy in ${c.part} copies {${from}}, which the map does not hold`,
        );
      return { anchor, scope, path: source.path, kind: source.kind };
    });
    trees.set(scope, treeOf(entries));
  }
}

/** Each made story: its one empty paragraph, the first block of its part's scope. */
function placeMade(
  trees: Map<StoryScope, StoryTree>,
  made: OpEffect["made"],
  parts: StoryParts | undefined,
): void {
  for (const m of made ?? []) {
    const scope = parts?.after.get(m.part);
    if (scope === undefined || trees.has(scope))
      throw new AnchorMapMismatch(`the story made in ${m.part} is no new story`);
    trees.set(scope, treeOf([{ anchor: m.anchor, scope, path: [0], kind: "paragraph" }]));
  }
}

/**
 * The anchor map after a batch with this effect, in draft `inDraft`. An inserted block with `firstIn` goes first in
 * that block; a note's block (`into`) goes last in its story; any other whose afterAnchor is null goes first in the
 * body story. Successive inserts at one place follow each other. Inserts are placed before deletes, so a block
 * inserted after one the batch deletes takes that block's place. `parts`: where the write can renumber the header
 * and footer stories; each block of a part it no longer shows must be among the deleted.
 */
export function inheritAnchors(
  parent: AnchorMap,
  effect: OpEffect,
  inDraft: DraftRev,
  parts?: StoryParts,
): AnchorMap {
  // A write that puts in, takes out and moves no block leaves each where it was.
  const still = [effect.inserted, effect.deleted, effect.copied, effect.made, effect.breaks, effect.comments].every((x) => x === undefined || x.length === 0);
  if (still && parent.entries.every((e) => follow(e.scope, parts) === e.scope)) return parent;
  const scopes = new Map<StoryScope, AnchorEntry[]>();
  for (const e of parent.entries) {
    const scope = follow(e.scope, parts);
    const of = scopes.get(scope) ?? [];
    of.push({ ...e, scope });
    scopes.set(scope, of);
  }
  if (!scopes.has("body")) scopes.set("body", []);
  const trees = new Map<StoryScope, StoryTree>([...scopes].map(([s, es]) => [s, treeOf(es)]));
  const find = (anchor: AnchorId): { node: Node; tree: StoryTree } | null => {
    for (const tree of trees.values())
      for (const node of walk(tree.root)) if (node.entry?.anchor === anchor) return { node, tree };
    return null;
  };
  placeCopies(trees, find, effect.copied, parts);
  placeMade(trees, effect.made, parts);
  placeInserted(trees, find, effect.inserted);
  for (const b of effect.breaks ?? []) takeBreak(trees, find, b);
  // A new comment's paragraph goes last in the comments story, as its w:comment goes last in comments.xml.
  for (const c of effect.comments) if (c.block !== null && c.action !== "reword") lastIn(trees, "cmt", c.block);
  const retired: RetiredAnchor[] = [...parent.retired];
  const gone = new Set(effect.deleted.map((d) => d.anchor));
  const retire = (anchor: AnchorId, byOp: OpId): void => {
    const hit = find(anchor);
    if (hit === null) return;
    // A paragraph whose words alone went shows the section break it holds, under no name of its own.
    const breaks = hit.node.children.filter((n) => n.entry?.kind === "section_mark" && !gone.has(n.entry.anchor));
    const over = hit.tree.parent.get(hit.node);
    if (breaks.length > 0 && over !== undefined) {
      const bare: Node = { entry: null, children: breaks };
      over.children[over.children.indexOf(hit.node)] = bare;
      hit.tree.parent.set(bare, over);
      for (const n of breaks) hit.tree.parent.set(n, bare);
      retired.push({ anchor, byOp, inDraft });
      return;
    }
    // A paragraph that showed only its section break has no anchor of its own: it goes with its last block.
    let node = hit.node;
    let up = hit.tree.parent.get(node);
    while (up !== undefined) {
      up.children.splice(up.children.indexOf(node), 1);
      if (up.entry !== null || up.children.length > 0) break;
      node = up;
      up = hit.tree.parent.get(node);
    }
    for (const n of [hit.node, ...walk(hit.node)])
      if (n.entry !== null) retired.push({ anchor: n.entry.anchor, byOp, inDraft });
  };
  for (const d of effect.deleted) retire(d.anchor, d.op);
  // A deleted thread's paragraphs leave the comments story, as its w:comment elements leave comments.xml, and a
  // reworded comment's all but one.
  for (const c of effect.comments) for (const a of c.gone ?? []) retire(a, c.op);
  const entries: AnchorEntry[] = [];
  for (const [scope, tree] of trees) {
    if (scope.startsWith("gone ") && tree.root.children.length > 0)
      throw new AnchorMapMismatch(
        `the blocks of ${scope.slice(5)}, a part no section names, live on`,
      );
    rebuild(tree.root, [], entries);
  }
  return { entries, retired };
}

type Find = (a: AnchorId) => { node: Node; tree: StoryTree } | null;

/**
 * Each inserted block in its place; one that goes where an earlier one of the batch went follows it, and so follows
 * what that one's operation put after it too: a new table's paragraph after it, or a table after its own paragraph
 * before it, as the writer puts each operation's markup after the one before's (ops/table-write.ts).
 */
function placeInserted(
  trees: Map<StoryScope, StoryTree>,
  find: Find,
  inserted: OpEffect["inserted"],
): void {
  const lastAt = new Map<string, AnchorId>();
  /** The place whose run of inserts a block ends last, by the block. */
  const ends = new Map<AnchorId, string>();
  for (const ins of inserted) {
    // A new note's block goes last in its story, as its note goes last in the notes part.
    if (ins.into !== undefined && ins.afterAnchor === null) {
      lastIn(trees, ins.into, ins.anchor);
      continue;
    }
    const kind = ins.kind ?? "paragraph";
    const own = ins.moved === true ? takenOut(find, ins.anchor) : null;
    if (own !== null) lastAt.delete(`after|${ins.anchor}`);
    const at = ins.firstIn === undefined ? `after|${ins.afterAnchor ?? ins.story ?? ""}` : `in|${ins.firstIn}`;
    const prior = lastAt.get(at);
    const run =
      prior === undefined && ins.firstIn === undefined && ins.afterAnchor !== null
        ? ends.get(ins.afterAnchor)
        : undefined;
    for (const place of run === undefined ? [at] : [at, run]) {
      const was = lastAt.get(place);
      if (was !== undefined && ends.get(was) === place) ends.delete(was);
      lastAt.set(place, ins.anchor);
      ends.set(ins.anchor, place);
    }
    if (prior !== undefined) insertAfter(trees, find, prior, ins.anchor, kind, own);
    else if (ins.firstIn !== undefined) insertFirstIn(find, ins.firstIn, ins.anchor, kind, own);
    else insertAfter(trees, find, ins.afterAnchor, ins.anchor, kind, own, ins.story);
  }
}

/** A section break's mark, from under the paragraph that held it to the new blocks after that paragraph's words. */
function takeBreak(
  trees: ReadonlyMap<StoryScope, StoryTree>,
  find: Find,
  { mark, to, alone }: NonNullable<OpEffect["breaks"]>[number],
): void {
  const [hit, onto] = [find(mark), find(to)];
  const held = hit?.tree.parent.get(hit.node);
  if (hit === null || onto === null || held === undefined)
    throw new AnchorMapMismatch(`the section break {${mark}} goes to {${to}}: one is not in the map`);
  held.children.splice(held.children.indexOf(hit.node), 1);
  if (alone) {
    insertAfter(trees, find, to, mark, "section_mark", null);
    return;
  }
  onto.node.children.push(hit.node);
  onto.tree.parent.set(hit.node, onto.node);
}

/** A block moved whole, taken with all under it out of the place it stood at. */
function takenOut(find: Find, anchor: AnchorId): Node {
  const hit = find(anchor);
  const up = hit?.tree.parent.get(hit.node);
  if (hit === null || up === undefined)
    throw new AnchorMapMismatch(`moved {${anchor}} is no block the map holds`);
  up.children.splice(up.children.indexOf(hit.node), 1);
  return hit.node;
}

/** A new block first in block `into`, or `own`, one moved there. */
function insertFirstIn(
  find: Find,
  into: AnchorId,
  anchor: AnchorId,
  kind: BlockKind,
  own: Node | null,
): void {
  const hit = find(into);
  if (hit === null || hit.node.entry === null)
    throw new AnchorMapMismatch(
      `inserted {${anchor}} goes into {${into}}, which the map does not hold`,
    );
  const fresh: Node = own ?? {
    entry: { anchor, scope: hit.node.entry.scope, path: [], kind },
    children: [],
  };
  hit.node.children.unshift(fresh);
  hit.tree.parent.set(fresh, hit.node);
}

/** A new paragraph, last in a story, made when the story has no block yet. */
function lastIn(trees: Map<StoryScope, StoryTree>, scope: StoryScope, anchor: AnchorId): void {
  if (!trees.has(scope)) trees.set(scope, treeOf([]));
  const tree = trees.get(scope);
  const fresh: Node = { entry: { anchor, scope, path: [], kind: "paragraph" }, children: [] };
  tree?.root.children.push(fresh);
  tree?.parent.set(fresh, tree.root);
}

/**
 * A new block's node. A new section break's mark sits under its paragraph, which shows no text and so has no
 * entry, as the projection places it.
 */
function freshNode(tree: StoryTree, entry: AnchorEntry): Node {
  if (entry.kind !== "section_mark") return { entry, children: [] };
  const mark: Node = { entry, children: [] };
  const paragraph: Node = { entry: null, children: [mark] };
  tree.parent.set(mark, paragraph);
  return paragraph;
}

function insertAfter(
  trees: ReadonlyMap<StoryScope, StoryTree>,
  find: Find,
  after: AnchorId | null,
  anchor: AnchorId,
  kind: BlockKind,
  own: Node | null,
  story: StoryScope = "body",
): void {
  const placed = (scope: StoryScope): AnchorEntry => ({ anchor, scope, path: [], kind });
  if (after === null) {
    const body = trees.get(story);
    if (body === undefined) return;
    const fresh = own ?? freshNode(body, placed(story));
    body.root.children.unshift(fresh);
    body.parent.set(fresh, body.root);
    return;
  }
  const hit = find(after);
  if (hit === null || hit.node.entry === null)
    throw new AnchorMapMismatch(
      `inserted {${anchor}} follows {${after}}, which the map does not hold`,
    );
  let node = hit.node;
  let up = hit.tree.parent.get(node);
  // A unit or section mark sits under its paragraph, which has no entry when it shows no text; a block inserted after
  // one goes after the paragraph.
  const upKind = up?.entry?.kind;
  const marked = hit.node.entry.kind === "opaque" || hit.node.entry.kind === "section_mark";
  const paragraph = upKind === undefined ? marked && up !== hit.tree.root : TEXT_KINDS.has(upKind);
  if (up !== undefined && paragraph) {
    node = up;
    up = hit.tree.parent.get(node);
  }
  if (up === undefined) return;
  const scope = hit.node.entry.scope;
  const fresh = own ?? freshNode(hit.tree, placed(scope));
  up.children.splice(up.children.indexOf(node) + 1, 0, fresh);
  hit.tree.parent.set(fresh, up);
}

/** What a PDF batch did to anchored units: the entries its ops made and the anchors they removed. */
export interface PdfAnchorEdits {
  readonly made: readonly { readonly op: OpId; readonly entry: PdfAnchorEntry }[];
  readonly removed: readonly { readonly op: OpId; readonly anchor: AnchorId }[];
}

/**
 * A PDF's anchor map after a batch, in draft `inDraft`. A PDF entry names its object or its place on a page, neither of
 * which a write moves, so every entry the batch did not remove stays as it is: a fill keeps the whole map. A
 * removed anchor retires by its op; a made entry joins with an anchor the map never issued.
 */
export function inheritPdfAnchors(
  parent: AnchorMap<PdfAnchorEntry>,
  edits: PdfAnchorEdits,
  inDraft: DraftRev,
): AnchorMap<PdfAnchorEntry> {
  const live = new Set(parent.entries.map((e) => e.anchor));
  const issued = issuedBy(parent);
  const gone = new Map<AnchorId, OpId>();
  for (const r of edits.removed) {
    if (!live.has(r.anchor))
      throw new AnchorMapMismatch(`removed {${r.anchor}} is not a live anchor of the map`);
    gone.set(r.anchor, r.op);
  }
  for (const m of edits.made) {
    if (issued.has(m.entry.anchor))
      throw new AnchorMapMismatch(`made {${m.entry.anchor}} was issued before`);
    issued.add(m.entry.anchor);
  }
  return {
    entries: [
      ...parent.entries.filter((e) => !gone.has(e.anchor)),
      ...edits.made.map((m) => m.entry),
    ],
    retired: [...parent.retired, ...[...gone].map(([anchor, byOp]) => ({ anchor, byOp, inDraft }))],
  };
}
