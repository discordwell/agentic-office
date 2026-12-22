// apply_layout: a layout of the slide's own master, each placeholder mapped (layout-map.ts) and written
// (layout-write.ts), and the slide's layout relationship naming the new layout. Empty placeholders with no counterpart
// go first through core/deck-write's delete, with every holder of a piece delete. A p:sp takes the new layout's place,
// a graphic frame the new box, a table its new top left, and a picture keeps its box (inferred). A placeholder a
// connector attaches to moves only with the connector, which is never rerouted, so a relayout that would move one
// refuses with connected_piece.
import type { RefusalReason } from "@agentic-office/contracts";
import type { AnchorId, Box, OpId, SlideKey, SlideOp } from "@agentic-office/types";
import { issuedBy, mintForOp } from "../../anchors/mint.ts";
import { prefixFor } from "../../deck-refs/run-rels.ts";
import { unitLine } from "../../deck-write/lines.ts";
import { relType } from "../../deck-write/parts.ts";
import { relationshipsOf } from "../../opc/index.ts";
import {
  masterOf,
  matchPlaceholder,
  type LayoutModel,
  type MasterModel,
  type PieceModel,
  type SlideModel,
} from "../../pml/index.ts";
import { A, P } from "../../pml/xml.ts";
import { fault, type SlideChain } from "./chain.ts";
import { recolour } from "./foot-colour.ts";
import { mapLayout, placeBox, type LayoutMap, type Mapped } from "./layout-map.ts";
import { relayoutSplices, type Remap } from "./layout-write.ts";
import { looseSplices } from "./loose.ts";
import { layoutNamed, layoutNotFound, slideAt } from "./resolve.ts";

type Relayout = Extract<SlideOp, { op: "apply_layout" }>;

/** The box a mapped piece takes: a picture with a box of its own keeps it, a table its size at the new top left. */
function newBox(layout: LayoutModel, master: MasterModel, x: Mapped): Box | null {
  if (x.piece.kind === "picture" && x.piece.xfrm !== null) return x.piece.box;
  const to = placeBox(layout, master, x.to)?.box ?? null;
  if (to === null) return null;
  return x.piece.kind === "table" ? { ...to, w: x.piece.box.w, h: x.piece.box.h } : to;
}

function connectorsOn(pieces: readonly PieceModel[]): PieceModel[] {
  return pieces.flatMap((p) => [
    ...(p.kind === "connector" ? [p] : []),
    ...connectorsOn(p.children),
  ]);
}

const sameBox = (a: Box, b: Box | null): boolean =>
  b !== null && a.x === b.x && a.y === b.y && a.w === b.w && a.h === b.h;

/** connected_piece for a mapped piece that would move while a connector that stays attaches to it. */
function connected(
  chain: SlideChain,
  slide: SlideModel,
  remaps: readonly Remap[],
): RefusalReason | null {
  const bound = chain.bound();
  const lines = connectorsOn(slide.pieces);
  for (const r of remaps) {
    if (sameBox(r.piece.box, r.box)) continue;
    const c = lines.filter(
      (k) => k.connector?.start === r.piece.fileId || k.connector?.end === r.piece.fileId,
    );
    const anchor = bound.anchorOf(slide.key, "piece", [slide.pieces.indexOf(r.piece)]);
    if (c.length === 0 || anchor === null) continue;
    const connectors = c.flatMap((k): AnchorId[] => {
      const a = bound.anchorOf(slide.key, "piece", [slide.pieces.indexOf(k)]);
      return a === null ? [] : [a];
    });
    return { code: "connected_piece", anchor, connectors };
  }
  return null;
}

function layoutFor(
  chain: SlideChain,
  slide: SlideModel,
  op: Relayout,
): { master: MasterModel; layout: LayoutModel } | RefusalReason {
  const deck = chain.state.deck;
  const master = masterOf(deck, slide);
  if (master === null) return fault(`slide ${slide.key} has no master`);
  const layout = layoutNamed(master, op.layout);
  if (layout !== null) return { master, layout };
  return deck.masters.some((m) => m !== master && layoutNamed(m, op.layout) !== null)
    ? { code: "unsupported_in_v1", capability: "cross_master_layout", anchor: op.slide }
    : layoutNotFound(deck.masters, master, op.layout);
}

export function applyLayout(
  chain: SlideChain,
  op: Relayout,
  index: number,
  id: OpId,
): RefusalReason | null {
  const at = slideAt(chain.bound(), op.slide, null);
  if (!at.ok) return at.reason;
  const slide = at.value.slide;
  const found = layoutFor(chain, slide, op);
  if ("code" in found) return found;
  const { master, layout } = found;
  if (layout.part === slide.layout) return { code: "no_change", index, why: "already_formatted" };
  const m = mapLayout(chain.bound(), chain.state.deck, slide, layout, op.put);
  if ("code" in m) return m;
  const was = master.layouts.find((l) => l.part === slide.layout);
  const remaps = m.mapped.map((x) => ({
    piece: x.piece,
    to: x.to,
    box: newBox(layout, master, x),
    colour: recolour(chain.plan(), master, [was, layout], x.piece.placeholder?.type),
  }));
  const no = connected(chain, slide, remaps) ?? unwritten(chain, slide, layout, m);
  if (no !== null) return no;
  const bound = chain.bound();
  const loose = m.loose.flatMap((x) => bound.anchorOf(slide.key, "piece", [x.i]) ?? []);
  const keep = m.mapped.map((x) => ({
    anchor: bound.anchorOf(slide.key, "piece", [x.i]),
    r: remaps[m.mapped.indexOf(x)],
  }));
  const drops = m.dropped.flatMap((d) => {
    const a = bound.anchorOf(slide.key, "piece", [d.i]);
    return a === null ? [] : [{ anchor: a, expect: d.piece.name }];
  });
  if (drops.length > 0) {
    const r = chain.write([{ op: "delete_units", targets: drops }], id);
    if (r !== null) return r;
  }
  return relayout(chain, op, id, slide.key, { layout, was: was ?? null, master }, m, { keep, loose });
}

/** A piece the new layout has no place for, in a part whose elements have other prefixes than PowerPoint's. */
function unwritten(chain: SlideChain, slide: SlideModel, layout: LayoutModel, m: LayoutMap): RefusalReason | null {
  const t = chain.plan().tokens(slide.part);
  const [first] = m.loose;
  const anchor = first === undefined ? null : chain.bound().anchorOf(slide.key, "piece", [first.i]);
  if (anchor === null || (prefixFor(t, P) === "p" && prefixFor(t, A) === "a")) return null;
  return { code: "placeholder_unmapped", anchor, layout: layout.name, free: m.added.map((p) => p.name) };
}

interface Kept {
  readonly keep: readonly { readonly anchor: AnchorId | null; readonly r: Remap | undefined }[];
  /** The pieces that stay where they stand, in no placeholder of the new layout. */
  readonly loose: readonly AnchorId[];
}
interface Between {
  readonly was: LayoutModel | null;
  readonly layout: LayoutModel;
  readonly master: MasterModel;
}

function relayout(
  chain: SlideChain,
  op: Relayout,
  id: OpId,
  key: SlideKey,
  { was, layout, master }: Between,
  m: LayoutMap,
  { keep, loose }: Kept,
): RefusalReason | null {
  const bound = chain.bound();
  const slide = chain.state.deck.slides.find((s) => s.key === key);
  if (slide === undefined) return fault(`slide ${key} is gone`);
  const remaps = keep.flatMap((k): (Remap & { anchor: AnchorId })[] => {
    const n = k.anchor === null ? null : bound.nodeOf(k.anchor);
    const piece = n === null ? undefined : slide.pieces[n.path[0] ?? -1];
    return k.anchor === null || piece === undefined || k.r === undefined
      ? []
      : [{ ...k.r, piece, anchor: k.anchor }];
  });
  const stay = loose.flatMap((anchor) => {
    const piece = slide.pieces[bound.nodeOf(anchor)?.path[0] ?? -1];
    if (piece?.placeholder == null) return [];
    return [{ anchor, piece, was: matchPlaceholder(was, master, piece.placeholder).layout }];
  });
  const plan = chain.plan();
  const t = plan.tokens(slide.part);
  const fits = prefixFor(t, P) === "p" && prefixFor(t, A) === "a";
  const added = fits ? m.added : [];
  const lang = /\slang="([^"]+)"/u.exec(t.source)?.[1] ?? "en-US";
  for (const s of relayoutSplices(t, plan.tokens(layout.part), remaps, added, lang))
    plan.splice(slide.part, s);
  if (was !== null) for (const s of looseSplices(t, plan.tokens(was.part), stay)) plan.splice(slide.part, s);
  const rel = relationshipsOf(chain.state.doc, slide.part).find((r) =>
    r.type.endsWith("/slideLayout"),
  );
  if (rel !== undefined) plan.unrelate(slide.part, rel.id);
  plan.relate(slide.part, relType("slideLayout"), { part: layout.part });
  const issued = issuedBy(chain.state.anchors);
  const made = added.map((_, k) => mintForOp(chain.ctx.proposal, id, 0x8000 + k, issued));
  const own = bound.anchorOf(key, "slide", []);
  const s = chain.step(plan, () => ({
    moved: [],
    made:
      own === null
        ? []
        : made.map((anchor) => ({ op: id, anchor, kind: "piece" as const, to: { lastIn: own } })),
    slides: [],
    removed: [],
  }));
  if (!s.ok) return s.reason;
  for (const x of stay)
    chain.said.push(`{${x.anchor}} has no place in the layout "${layout.name}": it stays where it stands, with the look it had`);
  return declared(chain, op, id, key, layout, remaps, made) ?? standing(chain, key, stay);
}

/** Checks that each piece the new layout has no place for is where it was. */
function standing(
  chain: SlideChain,
  key: SlideKey,
  stay: readonly { readonly anchor: AnchorId; readonly piece: PieceModel }[],
): RefusalReason | null {
  const slide = chain.state.deck.slides.find((s) => s.key === key);
  const moved = stay.find((x) => {
    const now = slide?.pieces[chain.bound().nodeOf(x.anchor)?.path[0] ?? -1];
    return now === undefined || !sameBox(now.box, x.piece.box);
  });
  return moved === undefined ? null : fault(`{${moved.anchor}} is not where it stood`);
}

/** The relayout checked against what it meant, then its units named: the slide, and every unit on it. */
function declared(
  chain: SlideChain,
  op: Relayout,
  id: OpId,
  key: SlideKey,
  layout: LayoutModel,
  remaps: readonly (Remap & { anchor: AnchorId })[],
  made: readonly AnchorId[],
): RefusalReason | null {
  const bound = chain.bound();
  const slide = chain.state.deck.slides.find((s) => s.key === key);
  if (slide?.layout !== layout.part) return fault(`slide ${key} does not name its new layout`);
  for (const r of remaps) {
    const n = bound.nodeOf(r.anchor);
    const piece = n === null ? undefined : slide.pieces[n.path[0] ?? -1];
    if (piece?.placeholder?.type !== r.to.type || piece.placeholder.idx !== r.to.idx)
      return fault(`{${r.anchor}} is not the new layout's ${r.to.name}`);
    if (r.box !== null && !sameBox(piece.box, r.box))
      return fault(`{${r.anchor}} is not at its new place`);
  }
  chain.fitAll(key);
  const index = chain.state.deck.slides.indexOf(slide);
  const want = unitLine(chain.state, { kind: "slide", anchor: op.slide, slide, index }, false);
  chain.name({
    op: id,
    anchor: op.slide,
    kind: "slide",
    box: null,
    ...(want === null ? {} : { want }),
  });
  for (const e of chain.state.anchors.entries)
    if (e.slide === key && e.kind !== "slide" && !made.includes(e.anchor))
      chain.name({ op: id, anchor: e.anchor, kind: e.kind, box: null });
  for (const a of made)
    chain.made.push({ op: id, anchor: a, kind: "piece", slide: index + 1, label: "", from: null });
  chain.row(id, op.slide, "relayout");
  return null;
}
