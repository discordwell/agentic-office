// The pieces of two slides, layouts or masters compared: which is which, then of each pair its place, its looks, its
// alt text, its words, and what a table, a chart, a picture or a diagram in it holds.
import type { PartName } from "@agentic-office/types";
import { packagePart, relationshipsOf } from "../opc/index.ts";
import type { PieceModel, SlideModel } from "../pml/index.ts";
import { A, attr, descendants, kid, nsAttr, P, R } from "../pml/xml.ts";
import { childElements, localName, tagName, textContent } from "../xml/access.ts";
import { canon, seenKids } from "./canon.ts";
import { compareCharts, type ChartDiff } from "./chart.ts";
import type { Ctx, PropDiff, Properties, SideCtx } from "./ctx.ts";
import { pairPieces, piecesIn, type PieceAt } from "./pair-pieces.ts";
import { ownPlace, samePlane } from "./plane.ts";
import { bodySeen, shapeSeen } from "./seen.ts";
import { bytesKey } from "./side.ts";
import { BODY, PICTURE, SHAPE } from "./stated.ts";
import { compareTables, type TableDiff } from "./table.ts";
import { bodyAlone, compareBodies, listSaid, outOfOrder, type BodyDiff } from "./text.ts";

/** A tree of pieces: a slide's, or a layout's or master's, with no slide. */
export interface Sheet {
  readonly side: SideCtx;
  readonly part: PartName;
  readonly slide: SlideModel | null;
  readonly pieces: readonly PieceModel[];
}

export interface PieceDiff {
  readonly a: PieceAt;
  readonly b: PieceAt;
  /** It stands before or behind others than it did, or in another group. */
  readonly moved: "order" | "group" | null;
  readonly place: boolean;
  readonly props: readonly PropDiff[];
  readonly alt: boolean;
  readonly body: BodyDiff | null;
  readonly table: TableDiff | null;
  readonly chart: ChartDiff | null;
  /** The words of a diagram in each, where they differ. */
  readonly diagram: readonly [a: string, b: string] | null;
}

export interface SheetDiff {
  readonly pairs: ReadonlyMap<PieceAt, PieceAt>;
  /** The pairs in which something differs. */
  readonly pieces: readonly PieceDiff[];
  readonly gone: readonly PieceAt[];
  readonly added: readonly PieceAt[];
  /** Diagrams, objects and ink that the program which wrote one deck anew left as a drawing of them, or lost. */
  readonly redrawn: readonly PieceAt[];
  /** What a shape of each slide is called in both, by its id. */
  readonly names: readonly [(id: number) => string, (id: number) => string];
}

/**
 * Places nearer than this, in the file's unit, are one: under a thousandth of an inch, and under two hundredths where a
 * program that wrote the deck anew worked each out again through the groups round it.
 */
const PLACE_NEAR = 800;
const PLACE_NEAR_ANEW = 18_000;
const PLACE_NEAR_GROUP = 60_000;
const near = (a: number, b: number, by: number): boolean => Math.abs(a - b) <= by;
/** Two turns as one hand sees them: 315 degrees are 45 the other way. */
const sameTurn = (a: number, b: number, by: number): boolean => Math.abs(((((a - b) % 360) + 540) % 360) - 180) <= by;

/** How a piece is turned and mirrored on the slide, with every group round it. */
function turned(at: PieceAt): { readonly turn: number; readonly h: boolean; readonly v: boolean } {
  const own = { turn: at.piece.rotation, h: at.piece.flipH, v: at.piece.flipV };
  if (at.parent === null) return own;
  const up = turned(at.parent);
  return { turn: (up.h !== up.v ? -own.turn : own.turn) + up.turn, h: own.h !== up.h, v: own.v !== up.v };
}
/** Which way a line runs on the slide, in degrees, whatever turn and mirroring its place is written with. */
function headingOf(at: PieceAt): number {
  const { turn, h, v } = turned(at);
  const [w, y] = [at.piece.xfrm?.cx ?? 0, at.piece.xfrm?.cy ?? 0];
  return (Math.atan2(v ? -y : y, h ? -w : w) * 180) / Math.PI + turn;
}

/** Whether a program that wrote the deck anew fitted this box to its words by itself, with an edge or its middle kept. */
function fitted(a: PieceModel, b: PieceModel, by: number): boolean {
  if (a.text === null || b.text === null || ![a, b].some((p) => p.text?.bodyPr.autofit?.kind === "grow")) return false;
  const kept = (p: number, w: number, q: number, v: number): boolean => near(p, q, by) || near(p + w, q + v, by) || near(p + w / 2, q + v / 2, by);
  // Words that wrap leave a box as wide as it is.
  const isLoose = [a, b].some((p) => p.text?.bodyPr.wrap === "none");
  if (!isLoose && !near(a.box.w, b.box.w, by)) return false;
  return kept(a.box.x, a.box.w, b.box.x, b.box.w) && kept(a.box.y, a.box.h, b.box.y, b.box.h);
}

/** How far all members of a group of a deck written anew went together, if they did: its own place says nothing there. */
export function shiftOf(x: PieceAt, y: PieceAt): readonly [number, number] {
  const [a, b] = [x.piece.box, y.piece.box];
  const [dx, dy] = [b.x + b.w / 2 - a.x - a.w / 2, b.y + b.h / 2 - a.y - a.h / 2];
  return near(a.w, b.w, PLACE_NEAR_GROUP) && near(a.h, b.h, PLACE_NEAR_GROUP) && !(near(dx, 0, PLACE_NEAR_GROUP) && near(dy, 0, PLACE_NEAR_GROUP)) ? [dx, dy] : [0, 0];
}

/** `samePlace` of a deck that a program wrote anew: by what is drawn, not by how its place is written. */
function samePlaceAnew(x: PieceAt, y: PieceAt, pairs: ReadonlyMap<PieceAt, PieceAt>): boolean {
  const [a, b] = [x.piece, y.piece];
  if (a.kind === "group") return shiftOf(x, y).every((d) => d === 0);
  const together = x.parent !== null && y.parent !== null && pairs.get(x.parent) === y.parent;
  const [dx, dy] = together ? shiftOf(x.parent, y.parent) : [0, 0];
  const by = x.parent === null ? PLACE_NEAR_ANEW : PLACE_NEAR_GROUP;
  const [t, u] = [turned(x), turned(y)];
  if (a.kind === "connector" ? !sameTurn(headingOf(x), headingOf(y), 3) && Math.max(a.box.w, a.box.h) > by : !sameTurn(t.turn, u.turn, 0.2) || t.h !== u.h || t.v !== u.v) return false;
  const at = near(a.box.x + dx, b.box.x, by) && near(a.box.y + dy, b.box.y, by);
  return (at && (a.kind === "table" || (near(a.box.w, b.box.w, by) && near(a.box.h, b.box.h, by)))) || fitted(a, b, by);
}

function samePlace(ctx: Ctx, x: PieceAt, y: PieceAt, pairs: ReadonlyMap<PieceAt, PieceAt>): boolean {
  const [a, b] = [x.piece, y.piece];
  if (a.boxFrom !== "slide" && b.boxFrom !== "slide" && a.rotation === b.rotation) return true;
  if (ctx.rewritten) return samePlaceAnew(x, y, pairs);
  if (!sameTurn(a.rotation, b.rotation, 0.05) || a.flipH !== b.flipH || a.flipV !== b.flipV) return false;
  const by = PLACE_NEAR;
  if (a.kind === "group") return samePlane(a, b, by);
  // A table is as large as its rows and columns are, which are compared by themselves.
  const isAt = (p: readonly number[], q: readonly number[]): boolean => p.every((v, k) => near(v, q[k] ?? 0, by) || (k > 1 && a.kind === "table"));
  const [p, q] = [ownPlace(a), ownPlace(b)];
  // A member stays where its group counts it, wherever the group went.
  const together = x.parent !== null && y.parent !== null && pairs.get(x.parent) === y.parent;
  return (together && isAt([p.x, p.y, p.cx, p.cy], [q.x, q.y, q.cx, q.cy])) || isAt([a.box.x, a.box.y, a.box.w, a.box.h], [b.box.x, b.box.y, b.box.w, b.box.h]);
}

const hasWords = (p: PieceModel): boolean => p.text?.paragraphs.some((x) => x.runs.some((r) => r.kind !== "text" || r.text.trim() !== "")) ?? false;
/** The date, the footer and the number of a slide, whose looks and order come with the layout a program writes. */
const isFoot = (p: PieceModel): boolean => ["dt", "ftr", "sldNum", "hdr"].includes(p.placeholder?.type ?? "");
/** A piece that shows nothing: an empty placeholder or group, a picture of no image, a box of no size. */
const isBlank = (p: PieceModel): boolean =>
  (p.placeholder !== null && p.kind === "text" && !hasWords(p) && (p.fill === "inherited" || p.fill === "none") && !p.outline) ||
  (p.kind === "group" && p.children.every(isBlank)) ||
  (p.picture !== null && p.picture.media === null && !p.picture.linked) ||
  (p.box.w === 0 && p.box.h === 0 && !hasWords(p));

/** What another program can keep only as it looks: it stands there then as a picture or a group of plain shapes. */
const REDRAWN: ReadonlySet<PieceModel["kind"]> = new Set(["smartart", "ole", "media", "ink", "chart", "other"]);
/** The pieces only one deck has that are one thing, once whole and once as another program redrew it, and lost ink. */
function redrawn(gone: readonly PieceAt[], added: readonly PieceAt[]): Set<PieceAt> {
  const out = new Set<PieceAt>();
  for (const [xs, ys] of [[gone, added], [added, gone]] as const)
    for (const x of xs) {
      if (!REDRAWN.has(x.piece.kind)) continue;
      const by = 5 * PLACE_NEAR_GROUP;
      const y = ys.find((q) => !out.has(q) && (["x", "y", "w", "h"] as const).every((k) => near(q.piece.box[k], x.piece.box[k], by)));
      if (y !== undefined || x.piece.kind === "ink") out.add(x);
      if (y !== undefined) out.add(y);
    }
  return out;
}

const PROPERTIES: ReadonlySet<string> = new Set(["spPr", "grpSpPr"]);
/** What a piece's own properties hold that says how it may be edited, or nothing. */
const UNSAID: ReadonlySet<string> = new Set(["ph", "spLocks", "picLocks", "grpSpLocks", "cxnSpLocks", "graphicFrameLocks", "custDataLst"]);

/** The parts a diagram, an object or ink draws from, each said by what it holds. */
export function heldSaid(x: Sheet, p: PieceModel): string {
  const doc = x.side.s.doc;
  return (p.kept?.parts ?? [])
    .map((part) => {
      if (packagePart(doc, part)?.xml == null) return bytesKey(doc, part);
      const said = p.kind === "smartart" && !/data\d*\.xml$/u.test(part) ? "" : canon(x.side.spelling(part), x.side.tokens(part).root);
      // By which id a slide leads to a diagram's drawing is no matter.
      return said.replace(/(dataModelExt [^>]*?\brelId=)[^\s>]*/gu, "$1");
    })
    .sort()
    .join("");
}

/** A diagram's words, in the order of its points. */
export function diagramWords(side: SideCtx, p: PieceModel): string {
  const part = p.kind === "smartart" ? p.kept?.parts.find((n) => /data\d*\.xml$/u.test(n)) : undefined;
  if (part === undefined) return "";
  const t = side.tokens(part);
  return descendants(t, t.root, "p", A).map((q) => descendants(t, q, "t", A).map((e) => textContent(t, e)).join("")).filter((w) => w !== "").join(" · ");
}

function pieceProperties(ctx: Ctx, x: Sheet, at: PieceAt, nameOf: (id: number) => string): Properties {
  const { piece } = at;
  const s = x.side.spelling(x.part);
  const t = s.t;
  const stated = new Map<string, string>();
  const say = (key: string, v: string | null | undefined): void => void (v != null && v !== "" && stated.set(key, v));
  for (const el of childElements(t, piece.src.token)) {
    const name = localName(tagName(t, el));
    if (PROPERTIES.has(name)) for (const [k, v] of x.side.stated(x.part, el, SHAPE)) stated.set(k, v);
    else if (name === "blipFill") for (const [k, v] of x.side.stated(x.part, el, PICTURE)) stated.set(k, v);
    else if (name === "style" && !ctx.rewritten) stated.set("style", canon(s, el));
    else if (/^nv\w+Pr$/u.test(name)) {
      for (const e of childElements(t, el))
        for (const c of childElements(t, e)) {
          const kind = localName(tagName(t, c));
          if (UNSAID.has(kind)) continue;
          if (kind === "stCxn" || kind === "endCxn") say(kind === "stCxn" ? "from" : "to", `${nameOf(Number(attr(t, c, "id")))} ${attr(t, c, "idx") ?? ""}`);
          else if (kind === "hlinkClick" || kind === "hlinkHover") say(kind === "hlinkClick" ? "link" : "hoverLink", linkSaid(x, c));
          else if (kind !== "extLst") say(kind, canon(s, c));
          else say("marks", seenKids(t, c).length === 0 ? null : canon(s, c));
        }
    }
  }
  if (piece.table !== null) stated.delete("line");
  // What lies behind a picture or a group is lost in some programs, and no eye finds it.
  if (ctx.rewritten && (piece.picture !== null || piece.kind === "group")) stated.delete("fill");
  if (piece.hidden) stated.set("hidden", "hidden");
  say("altTitle", piece.altTitle);
  if (!ctx.rewritten) {
    say("name", piece.name);
    say("placeholder", piece.placeholder === null ? null : `${piece.placeholder.type} ${piece.placeholder.idx}`);
  }
  if (piece.kind === "smartart") say("diagram", ctx.rewritten ? "a diagram" : heldSaid(x, piece));
  else if (piece.kept !== null && piece.kind !== "chart") say("object", heldSaid(x, piece));
  return { stated, seen: x.slide === null ? new Map() : shapeSeen(x.side.s, x.slide, piece, ctx.rewritten) };
}

function linkSaid(x: Sheet, el: number): string {
  const t = x.side.tokens(x.part);
  const [id, action] = [nsAttr(t, el, R, "id"), attr(t, el, "action")];
  const leads = id === undefined || id === "" || !relationshipsOf(x.side.s.doc, x.part).some((r) => r.id === id) ? (action ?? "") : x.side.target(x.part, id);
  return `${leads}${attr(t, el, "tooltip") === undefined ? "" : ` "${attr(t, el, "tooltip")}"`}`;
}

function bodyProperties(ctx: Ctx, x: Sheet, at: PieceAt): Properties {
  const { piece } = at;
  if (piece.text === null) return { stated: new Map(), seen: new Map() };
  const t = x.side.tokens(x.part);
  const stated = new Map(x.side.stated(x.part, kid(t, piece.text.src.token, "bodyPr", A), BODY));
  // Of a deck written anew its paragraphs say all that a list style gave them.
  if (ctx.rewritten) {
    // Each program fits words its own way, and what lies round none is nothing.
    stated.delete("autofit");
    for (const key of ["wrap", "upright", "rot"]) stated.delete(key);
    if (!hasWords(piece) || (piece.text.bodyPr.warp !== null && piece.text.bodyPr.warp !== "textNoShape")) stated.clear();
  }
  const list = ctx.rewritten ? null : listSaid({ side: x.side, part: x.part, slide: x.slide, at: { piece: at.path }, body: piece.text });
  if (list !== null) stated.set("listStyle", list);
  return { stated, seen: x.slide === null ? new Map() : bodySeen(x.side.s, x.slide, piece, ctx.rewritten) };
}

function comparePieces(ctx: Ctx, x: Sheet, y: Sheet, p: PieceAt, q: PieceAt, pairs: ReadonlyMap<PieceAt, PieceAt>, moved: PieceDiff["moved"], names: readonly [(id: number) => string, (id: number) => string]): PieceDiff {
  const [a, b] = [p.piece, q.piece];
  const text = a.text === null || b.text === null ? null : ([a.text, b.text] as const);
  const table = a.table === null || b.table === null ? null : ([a.table, b.table] as const);
  const words = [diagramWords(x.side, a), diagramWords(y.side, b)] as const;
  return {
    a: p,
    b: q,
    moved,
    place: !samePlace(ctx, p, q, pairs),
    // Some programs drop what a picture says to those who hear the slides.
    alt: (a.alt ?? "").trim() !== (b.alt ?? "").trim() && !(ctx.rewritten && (b.alt ?? "").trim() === ""),
    props: [
      // A name that came with another id is the program's: a hand that gives a box a name leaves its id.
      ...ctx.differing("box", pieceProperties(ctx, x, p, names[0]), pieceProperties(ctx, y, q, names[1])).filter((d) => d.key !== "box name" || a.fileId === b.fileId),
      ...(text === null ? [] : ctx.differing("body", bodyProperties(ctx, x, p), bodyProperties(ctx, y, q))),
    ],
    body:
      text === null
        ? bodyAlone(a.text, b.text)
        : compareBodies(
            ctx,
            { side: x.side, part: x.part, slide: x.slide, at: { piece: p.path }, body: text[0] },
            { side: y.side, part: y.part, slide: y.slide, at: { piece: q.path }, body: text[1] },
            isFoot(a) || (a.text?.bodyPr.warp ?? "textNoShape") !== "textNoShape",
          ),
    table:
      table === null
        ? null
        : compareTables(ctx, { side: x.side, slide: x.slide, path: p.path, piece: a, table: table[0], isAnew: ctx.rewritten }, { side: y.side, slide: y.slide, path: q.path, piece: b, table: table[1], isAnew: ctx.rewritten }),
    diagram: words[0] === words[1] ? null : words,
    chart: compareCharts(ctx, { slide: x.slide, piece: a }, { slide: y.slide, piece: b }),
  };
}

const bodyDiffers = (d: BodyDiff | null): boolean => d !== null && (d.gone.length > 0 || d.added.length > 0 || d.pairs.some((k) => k.moved || k.regions.length + k.looks.length + k.props.length > 0));
const tableDiffers = (d: TableDiff | null): boolean =>
  d !== null &&
  (d.cells.length + d.props.length + d.widths.length + d.heights.length > 0 || [d.rows, d.cols].some((l) => l.gone.length + l.added.length + l.moved.size > 0));
const differs = (d: PieceDiff): boolean =>
  d.moved !== null || d.place || d.alt || d.props.length > 0 || bodyDiffers(d.body) || tableDiffers(d.table) || d.chart !== null || d.diagram !== null;

/** The pieces that both have in one group, or at the top, that stand in another order. */
function reordered(pairs: ReadonlyMap<PieceAt, PieceAt>): Set<PieceAt> {
  const out = new Set<PieceAt>();
  const together = [...pairs].filter(([x, y]) => (x.parent === null ? y.parent === null : y.parent !== null && pairs.get(x.parent) === y.parent));
  for (const of of Map.groupBy(together, ([x]) => x.parent).values()) {
    const off = outOfOrder(of.map(([x, y]) => [x.path.at(-1) ?? 0, y.path.at(-1) ?? 0] as const));
    for (const [x] of of) if (off.has(x.path.at(-1) ?? 0)) out.add(x);
  }
  return out;
}

/** What a shape's id says in both decks: its pair's number, or that only this one has it. */
function idNames(pairs: ReadonlyMap<PieceAt, PieceAt>, xs: readonly PieceAt[], ys: readonly PieceAt[]): readonly [(id: number) => string, (id: number) => string] {
  const [a, b] = [new Map<number, string>(), new Map<number, string>()];
  xs.forEach((x, k) => {
    a.set(x.piece.fileId, `#${k}`);
    const y = pairs.get(x);
    if (y !== undefined) b.set(y.piece.fileId, `#${k}`);
  });
  ys.forEach((y) => b.has(y.piece.fileId) || b.set(y.piece.fileId, `new ${y.piece.name}`));
  return [(id) => a.get(id) ?? "none", (id) => b.get(id) ?? "none"];
}

const GROUNDS = new WeakMap<Ctx, boolean>();
/** Whether boxes that state the same look the same in both decks: one set of masters, read once for both, is under them. */
function isOneGround(ctx: Ctx): boolean {
  const had = GROUNDS.get(ctx);
  if (had !== undefined) return had;
  const [a, b] = [ctx.a.s.deck, ctx.b.s.deck];
  const made = !ctx.rewritten && a.masters.length === b.masters.length && a.masters.every((m, k) => m === b.masters[k]) && JSON.stringify(a.defaultTextStyle) === JSON.stringify(b.defaultTextStyle);
  GROUNDS.set(ctx, made);
  return made;
}
/** Whether two boxes on one ground are written alike to the letter, and name nothing beside them. */
function writtenAlike(x: Sheet, y: Sheet, { piece: p, parent }: PieceAt, { piece: q, parent: other }: PieceAt): boolean {
  if (parent !== null || other !== null || !(p.kind === "text" || p.kind === "shape") || p.kind !== q.kind || x.slide?.layout !== y.slide?.layout || p.src.to - p.src.from !== q.src.to - q.src.from) return false;
  const own = x.side.tokens(p.src.part).source.slice(p.src.from, p.src.to);
  return own === y.side.tokens(q.src.part).source.slice(q.src.from, q.src.to) && !/\sr:|<a:(?:stCxn|endCxn)\b/u.test(own);
}

export function compareSheets(ctx: Ctx, x: Sheet, y: Sheet): SheetDiff {
  const [xs, ys] = [piecesIn(x.pieces), piecesIn(y.pieces)];
  const pairs = pairPieces(ctx.a, ctx.b, xs, ys, !ctx.rewritten, x.slide === null ? null : (ctx.news?.on.get(x.slide.key)?.boxes ?? null));
  const off = reordered(pairs);
  const names = idNames(pairs, xs, ys);
  const movedOf = (p: PieceAt, q: PieceAt): PieceDiff["moved"] => {
    const together = p.parent === null ? q.parent === null : q.parent !== null && pairs.get(p.parent) === q.parent;
    if (ctx.rewritten && isFoot(p.piece)) return null;
    return !together ? "group" : off.has(p) ? "order" : null;
  };
  const taken = new Set(pairs.values());
  const isSeen = (p: PieceAt): boolean => !(ctx.rewritten && isBlank(p.piece));
  const [gone, added] = [xs.filter((p) => !pairs.has(p) && isSeen(p)), ys.filter((q) => !taken.has(q) && isSeen(q))];
  const same = ctx.rewritten ? redrawn(gone, added) : new Set<PieceAt>();
  /** Of a group that a diagram was redrawn as, the shapes in it are no pieces of their own. */
  const isOfSame = (p: PieceAt | null): boolean => p !== null && (same.has(p) || isOfSame(p.parent));
  return {
    pairs,
    pieces: [...pairs]
      .sort(([p], [q]) => xs.indexOf(p) - xs.indexOf(q))
      .flatMap(([p, q]) => {
        const moved = movedOf(p, q);
        const d = moved === null && isOneGround(ctx) && writtenAlike(x, y, p, q) ? null : comparePieces(ctx, x, y, p, q, pairs, moved, names);
        return d !== null && differs(d) ? [d] : [];
      }),
    gone: gone.filter((p) => !isOfSame(p)),
    added: added.filter((q) => !isOfSame(q)),
    redrawn: [...same],
    names,
  };
}

export { bodyDiffers };
