// A copy at a slide's top level (place `copy.on`): one target, a piece or a group's member of any slide, copied whole
// onto the slide `on` names, at the box the op gives. A group brings its members and a table its cells, with their
// words, looks, pictures and links; the target stays as it is. Every shape in the copy takes a new id, a line that joins
// two pieces of the copied group joins their copies, one joined to a piece not copied is joined to none, as PowerPoint
// pastes it, and what the copy names in its slide's relationships is named again in the new one's; a chart brings copies
// of its own parts, its workbook and its looks among them, so that neither chart changes with the other. It is drawn
// right in front of the piece of that slide `over` names, else in front of them all. Guards: a piece whose look or parts
// are its own slide's (a placeholder's words, a SmartArt diagram, an object) is not copied, and no copy goes wholly off
// the slide.
import type { RefusalReason } from "@agentic-office/contracts";
import type { AnchorId, AnchorMap, DeckAnchorEntry, OpId, PlaceOp } from "@agentic-office/types";
import { inches } from "@agentic-office/types";
import { carryRelationships } from "../../deck-refs/run-rels.ts";
import { wrongUnit } from "../../deck-write/target.ts";
import { relType } from "../../deck-write/parts.ts";
import { unitAt } from "../../deck-write/units.ts";
import { nodeKey, slideNodes } from "../../pieces/nodes.ts";
import { pieceLabel } from "../../pieces/views.ts";
import type { DeckModel, PieceModel, SlideModel } from "../../pml/index.ts";
import { A, attr, descendants, P } from "../../pml/xml.ts";
import { attributesOf, elementRange } from "../../xml/access.ts";
import { spliceXml, type XmlSplice } from "../../xml/patch.ts";
import type { XmlTokens } from "../../xml/tokenize.ts";
import { copier, copyPart } from "../slides/copy.ts";
import { copiedTo, forward, turnedOff90, type Placed } from "./frame.ts";
import type { Item } from "./place.ts";
import { offSlide } from "./place-guards.ts";
import type { LookWork } from "./work.ts";
import { pieceSplices } from "./write-pieces.ts";

type Copy = NonNullable<PlaceOp["copy"]>;

const invalid = (index: number, field: string, problem: string, expected: string): RefusalReason => ({
  code: "invalid_input",
  issues: [{ path: `ops[${index}].${field}`, problem, expected, didYouMean: null }],
});

const COPIED: ReadonlySet<PieceModel["kind"]> = new Set(["text", "shape", "picture", "connector", "group", "table", "chart"]);
/** Kinds whose place is their own once they are given a box, where a placeholder's words take their look from it. */
const PLACED: ReadonlySet<PieceModel["kind"]> = new Set(["picture", "table", "chart"]);

/** Why a piece cannot stand on another slide as it stands on its own, or null when it can. */
function uncarried(p: PieceModel): string | null {
  if (p.alternate || (p.kept !== null && p.kind !== "chart") || !COPIED.has(p.kind))
    return `a ${pieceLabel(p, null)}, which a copy does not carry`;
  if (p.placeholder !== null && !PLACED.has(p.kind))
    return "a placeholder, whose words take their look from its slide's layout";
  const why = p.children.map(uncarried).find((x) => x !== null);
  return why === undefined ? null : `a group with ${why}`;
}

/** The slide `on` names and the piece of it `over` names, null for none; or why there is none. */
function placeOn(
  w: LookWork,
  c: Copy & { readonly on: AnchorId },
  index: number,
): { readonly slide: SlideModel; readonly over: { piece: PieceModel; anchor: AnchorId } | null } | RefusalReason {
  const on = unitAt(w.d.bound, c.on);
  if (!on.ok) return on.reason;
  if (on.value.kind !== "slide") return wrongUnit(on.value, "a slide to put the copy on", null);
  const slide = on.value.slide;
  if (c.over === undefined) return { slide, over: null };
  const over = unitAt(w.d.bound, c.over);
  if (!over.ok) return over.reason;
  const u = over.value;
  if (u.kind !== "piece" || u.slide !== slide)
    return invalid(index, "copy.over", `{${c.over}} is no piece of {${c.on}}`, "a piece of the slide `on` names, in no group");
  return { slide, over: { piece: u.piece, anchor: u.anchor } };
}

/** The `xmlns` declarations `xml` needs that the part it goes to binds otherwise or not at all, for its first tag. */
function namespaces(from: XmlTokens, to: XmlTokens, xml: string): string {
  const bound = (t: XmlTokens): Map<string, string> =>
    new Map(attributesOf(t, t.root).flatMap((a) => (a.name.startsWith("xmlns:") ? [[a.name.slice(6), a.raw] as const] : [])));
  const there = bound(to);
  return [...bound(from)]
    .filter(([p, uri]) => there.get(p) !== uri && new RegExp(`[<\\s"]/?${p}(?::|[\\s"])`, "u").test(xml))
    .filter(([p]) => !new RegExp(`^<[^>]*\\sxmlns:${p}=`, "u").test(xml))
    .map(([p, uri]) => ` xmlns:${p}="${uri}"`)
    .join("");
}

/**
 * The splices that give each shape inside `el` a new id, and a line there the new ids of the shapes it joins; an end
 * joined to a shape outside `el` is joined to none.
 */
function newIds(t: XmlTokens, el: number, own: number, next: () => number): XmlSplice[] {
  const top = descendants(t, el, "cNvPr", P)[0];
  const ids = new Map<string, number>();
  const at = (i: number, value: number): XmlSplice[] => {
    const a = attributesOf(t, i).find((x) => x.name === "id");
    return a === undefined ? [] : [{ from: a.valueStart, to: a.valueEnd, text: String(value) }];
  };
  const shapes = descendants(t, el, "cNvPr", P).flatMap((i) => {
    const id = i === top ? own : next();
    ids.set(attr(t, i, "id") ?? "", id);
    return i === top ? [] : at(i, id);
  });
  const ends = [...descendants(t, el, "stCxn", A), ...descendants(t, el, "endCxn", A)];
  return [
    ...shapes,
    ...ends.flatMap((i) => {
      const id = ids.get(attr(t, i, "id") ?? "");
      return id === undefined ? [{ ...elementRange(t, i), text: "" }] : at(i, id);
    }),
  ];
}

/** The piece's element as it goes into `to`'s part: at its place there, under new ids, in no placeholder. */
function copyXml(w: LookWork, src: Item, placed: Placed, to: SlideModel): string {
  const { slide, piece } = src.u;
  const [t, there] = [w.d.plan.tokens(slide.part), w.d.plan.tokens(to.part)];
  const next = (): number => w.d.shapeIds.next(to.part, there);
  const id = next();
  const el = piece.src.token;
  const own = placed.own;
  const xfrm = { x: own.x, y: own.y, cx: own.cx, cy: own.cy };
  const ph = descendants(t, el, "ph", P).map((i) => ({ ...elementRange(t, i), text: "" }));
  const r = elementRange(t, el);
  const inner = [...pieceSplices(t, { piece, xfrm, id }), ...newIds(t, el, id, next), ...ph].map((s) => ({
    ...s,
    from: s.from - r.from,
    to: s.to - r.from,
  }));
  const c = copier(w.state.doc, w.d.plan, [...w.d.ctx.usedParts, ...w.d.newNames]);
  const xml = carryRelationships(
    w.state.doc,
    w.d.plan,
    spliceXml(t.source.slice(r.from, r.to), inner),
    { part: slide.part, t },
    { part: to.part, t: there },
    (type, part) => (type === relType("chart") ? copyPart(c, part) : part),
  );
  w.d.newNames.push(...c.copies.values());
  return xml.replace(/^<[^\s/>]+/u, (tag) => tag + namespaces(t, there, xml));
}

export function planOnto(
  w: LookWork,
  copy: Copy & { readonly on: AnchorId },
  src: Item,
  index: number,
  id: OpId,
): RefusalReason | null {
  const { anchor: from, piece } = src.u;
  if (copy.text !== null || copy.grow === true)
    return invalid(index, "copy", "`on` with `text` or `grow`", "`on` alone: the copy keeps its words, which are edited after");
  const why = uncarried(piece);
  if (why !== null)
    return invalid(index, "targets", `{${from}} is ${why}`, "a shape, text box, picture, table, chart, line, or a group of these");
  const at = placeOn(w, copy, index);
  if ("code" in at) return at;
  const { slide, over } = at;
  // Its own turn goes with it, a turn of its groups does not.
  if (turnedOff90({ own: { ...src.placed.own, rot: 0 }, groups: src.placed.groups }))
    return invalid(index, "targets", `{${from}} is in a group turned by other than a right angle`, "the whole group, or a piece of one that stands straight");
  const own = copiedTo({ own: src.placed.own, groups: [] }, copy);
  if (own === null) return { code: "unsupported_in_v1", capability: "rotated_resize", anchor: from };
  const placed: Placed = { own, groups: [] };
  const off = offSlide(w, [{ ...src, placed, resized: true }]);
  if (off !== null) return off;
  const anchor = w.d.mint(id);
  const box = forward(placed);
  w.added.push({
    ...{ op: id, slide, xml: copyXml(w, src, placed, slide), anchor, kind: "piece" },
    ...(over === null ? { after: null, to: { lastIn: copy.on } } : { after: over.piece, to: { after: over.anchor } }),
  });
  w.d.facts.made.push({ op: id, anchor, kind: "piece", slide: w.slideNumber(slide), label: piece.name, from });
  w.d.declare({ op: id, anchor, kind: "piece", text: null, box });
  w.facts.pieces.push({ op: id, anchor, before: null, after: box, what: `copy of {${from}}` });
  w.changed(slide, anchor);
  w.facts.said.push(
    `a copy of {${from}} on slide ${w.slideNumber(slide)} at x ${inches(box.x)} y ${inches(box.y)} w ${inches(box.w)} h ${inches(box.h)} in; nothing else moved`,
  );
  return null;
}

/** The anchors a copy's members and cells get, after the pieces of `map`; its paragraphs' come after (settleGroups). */
export function withInner(
  w: LookWork,
  deck: DeckModel,
  map: AnchorMap<DeckAnchorEntry>,
): AnchorMap<DeckAnchorEntry> {
  const at = new Map(map.entries.map((e) => [e.anchor, e] as const));
  const had = new Set(map.entries.map((e) => nodeKey(e.slide, e.kind, e.path)));
  const made = w.added.flatMap((a): DeckAnchorEntry[] => {
    const top = at.get(a.anchor);
    const slide = deck.slides.find((s) => s.key === a.slide.key);
    if (top === undefined || slide === undefined) return [];
    return slideNodes(deck, slide).flatMap((n) =>
      (n.kind === "member" || n.kind === "cell") &&
      top.path.every((x, i) => n.path[i] === x) &&
      !had.has(nodeKey(n.slide, n.kind, n.path))
        ? [{ format: "pptx", anchor: w.d.mint(a.op), kind: n.kind, slide: n.slide, path: n.path }]
        : [],
    );
  });
  return made.length === 0 ? map : { ...map, entries: [...map.entries, ...made] };
}
