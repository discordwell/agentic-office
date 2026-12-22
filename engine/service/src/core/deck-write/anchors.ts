// The anchor edits a batch declares, for core/anchors' inheritDeckAnchors. Three passes: a body that had one
// paragraph, which its piece's anchor stood for, gives that paragraph an anchor of its own once it holds more; then
// every paragraph moved, made and removed, each placed against the body's final order; then the bullet groups whose
// units the batch changed: a group anchor whose paragraph left its group retires, and a group that now needs one of
// its own gets one. Paths follow from the tree, so the map binds to the model read back or the batch is a core fault.
import type {
  AnchorId,
  AnchorMap,
  DeckAnchorEntry,
  OpId,
  SlideKey,
} from "@agentic-office/types";
import type { DeckPlace, DeckAnchorEdits } from "../anchors/deck-inherit.ts";
import { inheritDeckAnchors } from "../anchors/deck-inherit.ts";
import { bodyUnits, type BodyUnit } from "../pieces/groups.ts";
import { nodeKey, slideNodes, type DeckNode } from "../pieces/nodes.ts";
import type { DeckModel, SlideModel } from "../pml/index.ts";
import type { BodyWork, Slot } from "./body.ts";
import { paragraphAnchor } from "./units.ts";
import type { DeckWork, NewMember } from "./work.ts";

type Made = DeckAnchorEdits["made"][number];
type Moved = DeckAnchorEdits["moved"][number];

/** The anchor a live slot has once the first pass ran. */
function anchorOf(
  w: DeckWork,
  b: BodyWork,
  s: Slot,
  pre: ReadonlyMap<Slot, AnchorId>,
): AnchorId | null {
  if (s.made !== null) return s.made;
  if (s.moved !== null) return s.moved.anchor;
  if (s.origin === null) return null;
  const own = paragraphAnchor(w.bound, b.loc, s.origin);
  return own === b.loc.holder ? (pre.get(s) ?? null) : own;
}

const opOf = (w: DeckWork, b: BodyWork): OpId =>
  b.slots.find((s) => s.by !== null)?.by ?? w.opId(0);

/** Pass 1: an anchor for the one paragraph of a body that now holds several. */
function prePass(w: DeckWork): { made: Made[]; pre: Map<Slot, AnchorId> } {
  const made: Made[] = [];
  const pre = new Map<Slot, AnchorId>();
  for (const b of w.bodies.values()) {
    const s = b.slots.find((x) => x.origin === 0);
    if (
      b.loc.body.paragraphs.length !== 1 ||
      s === undefined ||
      s.gone !== null ||
      b.live().length < 2
    )
      continue;
    if (paragraphAnchor(w.bound, b.loc, 0) !== b.loc.holder) continue;
    const anchor = w.mint(opOf(w, b));
    pre.set(s, anchor);
    made.push({ op: opOf(w, b), anchor, kind: "paragraph", to: { firstIn: b.loc.holder } });
  }
  return { made, pre };
}

/** Pass 2: every slot whose place changed, against the body's final order. */
function mainPass(w: DeckWork, pre: ReadonlyMap<Slot, AnchorId>): { moved: Moved[]; made: Made[] } {
  const moved: Moved[] = [];
  const made: Made[] = [];
  for (const b of w.bodies.values()) {
    const live = b.live();
    const reordered = live.some(
      (s, k) => k > 0 && s.origin !== null && (live[k - 1]?.origin ?? -1) > s.origin,
    );
    let before: AnchorId | null = null;
    let lastStill: AnchorId | null = null;
    for (const s of live) {
      const a = anchorOf(w, b, s, pre);
      const op = s.by ?? opOf(w, b);
      if (a !== null && s.made !== null) {
        const to: DeckPlace = before === null ? { firstIn: b.loc.holder } : { after: before };
        made.push({ op, anchor: a, kind: "paragraph", to });
      } else if (a !== null && (s.moved !== null || reordered)) {
        const to: DeckPlace = lastStill === null ? { firstIn: b.loc.holder } : { after: lastStill };
        moved.push({ op, anchor: a, to });
      }
      if (a !== null) before = a;
      if (a !== null && s.made === null) lastStill = a;
    }
  }
  return { moved, made };
}

/** Removals whose unit lies under another removal are left to it, as removing a unit retires its subtree. */
function outerRemovals(w: DeckWork): DeckAnchorEdits["removed"] {
  const seen = new Set<AnchorId>();
  const nodes = w.anchors.removed.flatMap((r) => {
    if (seen.has(r.anchor)) return [];
    seen.add(r.anchor);
    const n = w.bound.nodeOf(r.anchor);
    return n === null ? [] : [{ r, n }];
  });
  return nodes
    .filter(
      ({ n }) =>
        !nodes.some(
          ({ n: m }) =>
            m !== n &&
            m.slide === n.slide &&
            m.kind !== "bullet_group" &&
            n.kind !== "bullet_group" &&
            m.path.length < n.path.length &&
            m.path.every((x, k) => n.path[k] === x),
        ),
    )
    .map(({ r }) => r);
}

/** A new group's members, each after the one before it, and theirs in them. */
const memberEdits = (op: OpId, group: AnchorId, members: readonly NewMember[]): Made[] =>
  members.flatMap((m): Made[] => [
    { op, anchor: m.anchor, kind: "member", to: { lastIn: group } },
    ...m.paragraphs.map((a): Made => ({ op, anchor: a, kind: "paragraph", to: { lastIn: m.anchor } })),
    ...memberEdits(op, m.anchor, m.members ?? []),
  ]);

function newPieceEdits(w: DeckWork): Made[] {
  const out: Made[] = [];
  for (const p of w.pieces) {
    const slide = w.bound.anchorOf(p.slide.key, "slide", []);
    if (slide === null) continue;
    out.push({ op: p.op, anchor: p.anchor, kind: "piece", to: { lastIn: slide } });
    for (const a of p.paragraphs)
      out.push({ op: p.op, anchor: a, kind: "paragraph", to: { lastIn: p.anchor } });
    out.push(...memberEdits(p.op, p.anchor, p.members ?? []));
  }
  for (const n of w.notes.values()) {
    const notes = w.bound.anchorOf(n.slide.key, "notes", [-1]);
    if (notes === null) continue;
    for (const a of n.anchors)
      out.push({ op: n.op, anchor: a, kind: "paragraph", to: { lastIn: notes } });
  }
  return out;
}

const cellEntry = (
  slide: SlideKey,
  anchor: AnchorId,
  path: readonly number[],
): DeckAnchorEntry => ({ format: "pptx", anchor, kind: "cell", slide, path });

/**
 * Pass 2b, by path, since a table row holds no anchor of its own to place a unit against: each new table's cells, and
 * each rewritten table's cells moved to their new row and column, retired with their paragraphs when their row or
 * column went, and made where the op added one.
 */
function tableAnchors(w: DeckWork, map: AnchorMap<DeckAnchorEntry>): AnchorMap<DeckAnchorEntry> {
  if (w.tables.length === 0 && w.pieces.every((p) => p.cells === undefined)) return map;
  let entries = [...map.entries];
  const retired = [...map.retired];
  const find = (a: AnchorId): DeckAnchorEntry | undefined => entries.find((e) => e.anchor === a);
  for (const p of w.pieces) {
    const at = find(p.anchor);
    if (p.cells === undefined || at === undefined) continue;
    p.cells.forEach((row, r) =>
      row.forEach((a, c) => entries.push(cellEntry(at.slide, a, [...at.path, r, c]))),
    );
  }
  for (const t of w.tables) {
    const at = find(t.anchor);
    if (at === undefined) continue;
    const n = at.path.length;
    const under = (e: DeckAnchorEntry): boolean =>
      e.slide === at.slide && e.path.length > n + 1 && at.path.every((x, i) => e.path[i] === x);
    entries = entries.flatMap((e) => {
      if (!under(e)) return [e];
      const r = t.rows[e.path[n] ?? -1] ?? null;
      const c = t.cols[e.path[n + 1] ?? -1] ?? null;
      if (r !== null && c !== null)
        return [{ ...e, path: [...at.path, r, c, ...e.path.slice(n + 2)] }];
      retired.push({ anchor: e.anchor, byOp: t.op, inDraft: w.ctx.draft });
      return [];
    });
    for (const m of t.made) entries.push(cellEntry(at.slide, m.anchor, [...at.path, m.row, m.col]));
  }
  return { entries, retired };
}

/** The map after passes 1, 2 and 2b. */
export function inheritedMap(w: DeckWork): AnchorMap<DeckAnchorEntry> {
  const first = prePass(w);
  const one =
    first.made.length === 0
      ? w.state.anchors
      : inheritDeckAnchors(
          w.state.anchors,
          { moved: [], made: first.made, slides: [], removed: [] },
          w.ctx.draft,
        );
  const main = mainPass(w, first.pre);
  return tableAnchors(
    w,
    inheritDeckAnchors(
      one,
      {
        moved: main.moved,
        made: [...main.made, ...newPieceEdits(w)],
        slides: [],
        removed: outerRemovals(w),
      },
      w.ctx.draft,
    ),
  );
}

interface Settle {
  readonly w: DeckWork;
  readonly next: DeckModel;
  readonly slide: SlideModel;
  readonly nodes: readonly DeckNode[];
  /** Each anchored unit's anchor by its node key, what pass 3 makes among them. */
  readonly at: Map<string, AnchorId>;
  readonly made: Made[];
  readonly removed: { op: OpId; anchor: AnchorId }[];
  readonly op: OpId;
}

/** The group unit of a body that holds paragraph p, or undefined. */
function groupHolding(c: Settle, piece: readonly number[], p: number): BodyUnit | undefined {
  if (piece[0] === -1) return undefined;
  return bodyUnits(c.next, c.slide, piece).find(
    (u) => u.group !== null && u.group.first <= p && p <= u.group.last,
  );
}

/** Group anchors whose paragraph left its group, or that name a group another anchor names, retire. */
function retireGroups(c: Settle, map: AnchorMap<DeckAnchorEntry>): Set<string> {
  const claimed = new Set<string>();
  for (const g of map.entries.filter((e) => e.slide === c.slide.key && e.kind === "bullet_group")) {
    const piece = g.path.slice(0, -1);
    const unit = groupHolding(c, piece, g.path.at(-1) ?? -1);
    const key = unit === undefined ? null : `${piece.join(".")}|${unit.first}`;
    if (key === null || claimed.has(key)) c.removed.push({ op: c.op, anchor: g.anchor });
    else claimed.add(key);
  }
  return claimed;
}

/** A required paragraph with no anchor gets one, placed after the paragraph before it or first in its holder. */
function mintParagraph(c: Settle, n: Pick<DeckNode, "path">): void {
  if (c.at.has(nodeKey(c.slide.key, "paragraph", n.path))) return;
  const p = n.path.at(-1) ?? 0;
  const up = n.path.slice(0, -1);
  const kind =
    up[0] === -1
      ? "notes"
      : c.nodes.find(
          (x) =>
            x.kind !== "paragraph" &&
            x.kind !== "bullet_group" &&
            x.path.join(".") === up.join("."),
        )?.kind;
  const holder = kind === undefined ? undefined : c.at.get(nodeKey(c.slide.key, kind, up));
  if (holder === undefined) return;
  const prev = p === 0 ? undefined : c.at.get(nodeKey(c.slide.key, "paragraph", [...up, p - 1]));
  const anchor = c.w.mint(c.op);
  c.made.push({
    op: c.op,
    anchor,
    kind: "paragraph",
    to: prev === undefined ? { firstIn: holder } : { after: prev },
  });
  c.at.set(nodeKey(c.slide.key, "paragraph", n.path), anchor);
}

/**
 * A group a body now needs an anchor for, that no anchor names, gets one on its first paragraph. A group's node stands
 * before its paragraphs', so in a body just made, a copied card's, that paragraph gets its own first.
 */
function mintGroup(c: Settle, n: DeckNode, claimed: ReadonlySet<string>): void {
  const piece = n.path.slice(0, -1);
  const unit = bodyUnits(c.next, c.slide, piece).find(
    (u) => u.group !== null && u.group.first === n.path.at(-1),
  );
  if (unit === undefined || claimed.has(`${piece.join(".")}|${unit.first}`)) return;
  mintParagraph(c, n);
  const host = c.at.get(nodeKey(c.slide.key, "paragraph", n.path));
  if (host !== undefined)
    c.made.push({ op: c.op, anchor: c.w.mint(c.op), kind: "bullet_group", to: { group: host } });
}

/** Pass 3 on the model read back: bullet-group anchors retired or minted where the batch changed a body's units. */
export function settleGroups(
  w: DeckWork,
  next: DeckModel,
  map: AnchorMap<DeckAnchorEntry>,
  touched: ReadonlySet<SlideKey>,
): AnchorMap<DeckAnchorEntry> {
  const at = new Map(map.entries.map((e) => [nodeKey(e.slide, e.kind, e.path), e.anchor] as const));
  const made: Made[] = [];
  const removed: { op: OpId; anchor: AnchorId }[] = [];
  for (const slide of next.slides) {
    if (!touched.has(slide.key)) continue;
    const c: Settle = {
      w,
      next,
      slide,
      nodes: slideNodes(next, slide),
      at,
      made,
      removed,
      op: w.opId(0),
    };
    const claimed = retireGroups(c, map);
    for (const n of c.nodes) {
      if (!n.required) continue;
      if (n.kind === "paragraph") mintParagraph(c, n);
      else if (n.kind === "bullet_group") mintGroup(c, n, claimed);
    }
  }
  if (made.length === 0 && removed.length === 0) return map;
  return inheritDeckAnchors(map, { moved: [], made, slides: [], removed }, w.ctx.draft);
}
