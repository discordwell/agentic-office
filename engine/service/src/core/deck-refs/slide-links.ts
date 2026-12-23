// The slide_links holder: a part that stays may reach the deleted slide's part by a
// relationship its markup names: a run's slide jump (a:hlinkClick or a:hlinkMouseOver with ppaction://hlinksldjump), a
// shape's action setting or action button (the a:hlinkClick of its p:cNvPr), a slide or section zoom, or the outline
// view's slide list in viewProps.xml. A delete refuses with would_break_links while any link remains, unless the call
// says links: "remove", which takes each run and shape link away with its relationship and lists it. A zoom refuses
// unless links: "remove", and then the delete takes the zoom's piece away first (zoomsTo). A markup this holder does
// not know, and a link on a layout or master, which has no anchor and is edited only as a master, refuse either way.
// presentation.xml's own lists are p:sldIdLst's and the custom_shows holder's.
import type { RefusalReason } from "@agentic-office/contracts";
import type { AnchorId, PartName } from "@agentic-office/types";
import type { BoundDeck } from "../anchors/deck-bind.ts";
import { cellBody, notesBody, paragraphAnchor, pieceBody } from "../deck-write/units.ts";
import { packageParts, packagePart, partKey, relationshipsOf } from "../opc/index.ts";
import type { PieceModel, SlideModel } from "../pml/index.ts";
import { R } from "../pml/xml.ts";
import {
  attributesOf,
  elementRange,
  isElement,
  localName,
  resolvePrefix,
  prefixOf,
  tagName,
} from "../xml/access.ts";
import { decodeAttribute } from "../xml/escape.ts";
import type { XmlTokens } from "../xml/tokenize.ts";
import {
  partTokens,
  type PartTokenEdit,
  type SlideDeleted,
  type SlideHolder,
} from "./slide-holders.ts";

type LinkKind = Extract<RefusalReason, { code: "would_break_links" }>["links"][number]["kind"];
type Found = "hyperlink" | "action" | "zoom" | "view" | "list" | "unknown_extension";

const LINKS: ReadonlySet<string> = new Set(["hlinkClick", "hlinkHover", "hlinkMouseOver"]);

/** Every part the package reaches from its root without passing through `not`. */
export function reachedWithout(doc: SlideDeleted["state"]["doc"], not: PartName): Set<string> {
  const skip = partKey(not);
  const seen = new Set<string>();
  const queue: (PartName | null)[] = [null];
  for (let source = queue.shift(); source !== undefined; source = queue.shift())
    for (const r of relationshipsOf(doc, source)) {
      if (r.part === null) continue;
      const k = partKey(r.part);
      if (k === skip || seen.has(k) || packagePart(doc, r.part) === undefined) continue;
      seen.add(k);
      queue.push(r.part);
    }
  return seen;
}

/** The elements of a part that name relationship `id` by an attribute in the relationships namespace. */
function naming(t: XmlTokens, id: string): number[] {
  const out: number[] = [];
  for (let i = 0; i < t.count; i++) {
    if (!isElement(t, i)) continue;
    for (const a of attributesOf(t, i)) {
      const pfx = prefixOf(a.name);
      if (pfx === "" || pfx === "xmlns" || resolvePrefix(t, i, pfx) !== R) continue;
      if (decodeAttribute(a.raw) === id) {
        out.push(i);
        break;
      }
    }
  }
  return out;
}

/**
 * A zoom (PowerPoint 2016's slide, section and summary zoom) is an mc:AlternateContent whose Choice holds the zoom,
 * naming its slide by p:sldId, and whose Fallback is a picture whose action names the slide's relationship (inferred
 * from Office's published extension list, not from a saved file). Taking the Fallback's link would leave the zoom.
 */
function inZoom(t: XmlTokens, el: number): boolean {
  for (let p = t.parent[el] ?? -1; p !== -1; p = t.parent[p] ?? -1) {
    if (localName(tagName(t, p)) !== "AlternateContent") continue;
    const end = t.pair[p] ?? p;
    for (let i = p + 1; i < end; i++)
      if (isElement(t, i) && localName(tagName(t, i)).endsWith("Zm")) return true;
  }
  return false;
}

function kindOf(t: XmlTokens, el: number, main: boolean): Found {
  const local = localName(tagName(t, el));
  const parent = t.parent[el] ?? -1;
  const up = parent < 0 ? "" : localName(tagName(t, parent));
  if (inZoom(t, el)) return "zoom";
  if (LINKS.has(local)) return up === "cNvPr" ? "action" : "hyperlink";
  if (main && (local === "sldId" || (local === "sld" && up === "sldLst"))) return "list";
  if (localName(tagName(t, t.root)) === "viewPr" && local === "sld") return "view";
  return /Zm/u.test(local) ? "zoom" : "unknown_extension";
}

function within(src: { readonly from: number; readonly to: number }, at: number): boolean {
  return src.from <= at && at < src.to;
}

function inPieces(
  bound: BoundDeck,
  slide: SlideModel,
  index: number,
  pieces: readonly PieceModel[],
  path: readonly number[],
  at: number,
): AnchorId | null {
  for (const [i, p] of pieces.entries()) {
    if (!within(p.src, at)) continue;
    const here = [...path, i];
    const inner = inPieces(bound, slide, index, p.children, here, at);
    if (inner !== null) return inner;
    const body = pieceBody(bound, slide, index, here, p);
    const k = body?.body.paragraphs.findIndex((x) => within(x.src, at)) ?? -1;
    if (body !== null && k >= 0) return paragraphAnchor(bound, body, k);
    for (const [r, row] of (p.table?.rows ?? []).entries())
      for (const [c, cell] of row.cells.entries()) {
        if (!within(cell.src, at)) continue;
        const cb = cellBody(bound, slide, index, here, p, [r, c]);
        const q = cb?.body.paragraphs.findIndex((x) => within(x.src, at)) ?? -1;
        if (cb !== null) return q >= 0 ? paragraphAnchor(bound, cb, q) : cb.holder;
      }
    return bound.anchorOf(slide.key, here.length > 1 ? "member" : "piece", here);
  }
  return null;
}

/** The unit whose markup holds offset `at` of `part`, with its slide's number: a slide's or its notes'. */
export function unitAtOffset(
  bound: BoundDeck,
  part: PartName,
  at: number,
): { readonly anchor: AnchorId; readonly slide: number; readonly notes: boolean } | null {
  const k = partKey(part);
  for (const [index, slide] of bound.deck.slides.entries()) {
    const own = bound.anchorOf(slide.key, "slide", []);
    if (own === null) continue;
    if (partKey(slide.part) === k) {
      const a = inPieces(bound, slide, index, slide.pieces, [], at) ?? own;
      return { anchor: a, slide: index + 1, notes: false };
    }
    if (slide.notes === null || partKey(slide.notes.part) !== k) continue;
    const body = notesBody(bound, slide, index);
    const p = body?.body.paragraphs.findIndex((x) => within(x.src, at)) ?? -1;
    const a =
      body === null
        ? (bound.anchorOf(slide.key, "notes", [-1]) ?? own)
        : p >= 0
          ? paragraphAnchor(bound, body, p)
          : body.holder;
    return { anchor: a, slide: index + 1, notes: true };
  }
  return null;
}

type LinkUnit = ReturnType<typeof unitAtOffset>;

interface Link {
  readonly part: PartName;
  /** The part is presentation.xml, whose p:sldIdLst and custom shows the delete and custom_shows answer. */
  readonly main: boolean;
  readonly rel: string;
  /** Each element that names the relationship, with the unit it is in: words copied beside others share theirs. */
  readonly els: readonly { readonly el: number; readonly kind: Found; readonly unit: LinkUnit }[];
}

const isLink = (k: Found): boolean => k === "hyperlink" || k === "action";
const shown = (k: Found): k is Extract<Found, LinkKind> =>
  k === "hyperlink" || k === "action" || k === "zoom";

/** Every relationship of a part that stays which reaches the slide, with the markup that names it. */
function linksTo(d: SlideDeleted): Link[] {
  const doc = d.state.doc;
  const main = partKey(d.state.deck.part);
  const stays = reachedWithout(doc, d.slide.part);
  const out: Link[] = [];
  for (const p of packageParts(doc)) {
    if (!stays.has(partKey(p.name))) continue;
    const rels = relationshipsOf(doc, p.name).filter(
      (r) => r.part !== null && partKey(r.part) === partKey(d.slide.part),
    );
    const t = rels.length === 0 ? null : partTokens(doc, p.name);
    const isMain = partKey(p.name) === main;
    for (const r of rels) {
      const unitOf = (at: number | undefined): LinkUnit => (at === undefined ? null : unitAtOffset(d.bound, p.name, at));
      const els = (t === null ? [] : naming(t, r.id).map((el) => ({ el, kind: kindOf(t, el, isMain), at: t.start[el] }))).map(
        ({ el, kind, at }) => ({ el, kind, unit: kind === "list" || kind === "view" ? null : unitOf(at) }),
      );
      out.push({ part: p.name, main: isMain, rel: r.id, els });
    }
  }
  return out;
}

/** The mc:AlternateContent that holds element `el`, or null. */
function alternateOf(t: XmlTokens, el: number): number | null {
  for (let p = t.parent[el] ?? -1; p !== -1; p = t.parent[p] ?? -1)
    if (localName(tagName(t, p)) === "AlternateContent") return p;
  return null;
}

/**
 * The zooms on slides that stay which show the deleted slide, each by its piece's anchor, name and slide number. Under
 * links: "remove" the delete takes each away whole through core/deck-write's delete_units before the slide goes, so
 * no zoom is left with half its markup; the holder then finds no zoom.
 */
export function zoomsTo(d: SlideDeleted): readonly {
  readonly anchor: AnchorId;
  readonly name: string;
  readonly slide: number;
}[] {
  const out: { anchor: AnchorId; name: string; slide: number }[] = [];
  for (const l of linksTo(d)) {
    const zoom = l.els.find((e) => e.kind === "zoom");
    const index = d.bound.deck.slides.findIndex((s) => partKey(s.part) === partKey(l.part));
    const slide = d.bound.deck.slides[index];
    if (zoom === undefined || slide === undefined) continue;
    const t = partTokens(d.state.doc, l.part);
    const ac = t === null ? null : alternateOf(t, zoom.el);
    if (t === null || ac === null) continue;
    const range = elementRange(t, ac);
    for (const [i, p] of slide.pieces.entries()) {
      const anchor = d.bound.anchorOf(slide.key, "piece", [i]);
      if (p.alternate && anchor !== null && within(range, p.src.from))
        out.push({ anchor, name: p.name, slide: index + 1 });
    }
  }
  return out;
}

/** What a delete must take away: markup other than presentation.xml's own lists, or a relationship nothing names. */
const toTake = (l: Link): boolean =>
  l.els.some((e) => e.kind !== "list") || (l.els.length === 0 && !l.main);

function refusal(d: SlideDeleted, links: readonly Link[]): RefusalReason {
  const listed = links.flatMap((l) =>
    l.els
      .filter((e) => e.kind !== "view" && e.kind !== "list")
      .slice(0, 1)
      .map((e) => ({
        from: e.unit?.anchor ?? d.anchor,
        slide: e.unit?.slide ?? d.number,
        kind: shown(e.kind) ? e.kind : ("unknown_extension" as const),
      })),
  );
  return { code: "would_break_links", slide: d.anchor, links: listed };
}

/** Why the links refuse the delete, or null when the delete may take them. */
function refused(d: SlideDeleted, links: readonly Link[]): RefusalReason | null {
  if (links.some((l) => l.els.some((e) => isLink(e.kind) && e.unit === null)))
    return { code: "unsupported_in_v1", capability: "master_edit", anchor: d.anchor };
  const kinds = links.flatMap((l) => l.els.map((e) => e.kind));
  const fixed = kinds.some((k) => k === "zoom" || k === "unknown_extension");
  return fixed || (kinds.some(isLink) && d.links === "refuse") ? refusal(d, links) : null;
}

export const SLIDE_LINKS: SlideHolder = {
  kind: "slide_links",
  deleted(d) {
    const links = linksTo(d).filter(toTake);
    const no = refused(d, links);
    if (no !== null) return { ok: false, reason: no };
    const edits: PartTokenEdit[] = [];
    const removed: string[] = [];
    const changed: AnchorId[] = [];
    for (const l of links) {
      for (const e of l.els) edits.push({ part: l.part, edit: { remove: e.el } });
      const units = new Map(l.els.flatMap((e) => (e.unit === null || !isLink(e.kind) ? [] : [[e.unit.anchor, e.unit] as const])));
      for (const [anchor, unit] of units) {
        changed.push(anchor);
        const where = unit.notes ? `in slide ${d.before(unit.slide)}'s notes` : `on slide ${d.before(unit.slide)}`;
        removed.push(`the link ${where} to slide ${d.number}`);
      }
    }
    return {
      ok: true,
      edits,
      unrelate: links.map((l) => ({ source: l.part, id: l.rel })),
      removed,
      changed,
    };
  },
};
