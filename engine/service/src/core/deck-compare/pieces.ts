// The pieces of two slides, layouts or masters compared: which is which, then of each pair its place, its looks, its
// alt text, its words, and what a table, a chart, a picture or a diagram in it holds.
import type { PartName } from "@agentic-office/types";
import { packagePart, relationshipsOf } from "../opc/index.ts";
import type { PieceModel, SlideModel } from "../pml/index.ts";
import { A, attr, descendants, kid, nsAttr, P, R } from "../pml/xml.ts";
import { childElements, localName, tagName, textContent } from "../xml/access.ts";
import { canon } from "./canon.ts";
import { compareCharts, type ChartDiff } from "./chart.ts";
import type { Ctx, PropDiff, Properties, SideCtx } from "./ctx.ts";
import { pairPieces, piecesIn, type PieceAt } from "./pair-pieces.ts";
import { bodySeen, shapeSeen } from "./seen.ts";
import { bytesKey } from "./side.ts";
import { BODY, PICTURE, SHAPE } from "./stated.ts";
import { compareTables, type TableDiff } from "./table.ts";
import { compareBodies, listSaid, outOfOrder, type BodyDiff } from "./text.ts";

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
}

export interface SheetDiff {
  readonly pairs: ReadonlyMap<PieceAt, PieceAt>;
  /** The pairs in which something differs. */
  readonly pieces: readonly PieceDiff[];
  readonly gone: readonly PieceAt[];
  readonly added: readonly PieceAt[];
}

/** Places nearer than this, in the file's unit, are one: under a thousandth of an inch. */
const PLACE_NEAR = 800;
const near = (a: number, b: number, by = PLACE_NEAR): boolean => Math.abs(a - b) <= by;

/** Where `child` lies once the group round it went from `from` to `to`. */
function carried(child: PieceModel["box"], from: PieceModel["box"], to: PieceModel["box"]): readonly number[] {
  const [kx, ky] = [from.w === 0 ? 1 : to.w / from.w, from.h === 0 ? 1 : to.h / from.h];
  return [to.x + (child.x - from.x) * kx, to.y + (child.y - from.y) * ky, child.w * kx, child.h * ky];
}

function samePlace(x: PieceAt, y: PieceAt, pairs: ReadonlyMap<PieceAt, PieceAt>): boolean {
  const [a, b] = [x.piece, y.piece];
  if (!near(a.rotation, b.rotation, 0.05) || a.flipH !== b.flipH || a.flipV !== b.flipV) return false;
  // What takes its place from its layout, in both decks, moves with it and not by itself.
  if (a.boxFrom !== "slide" && b.boxFrom !== "slide") return true;
  const together = x.parent !== null && y.parent !== null && pairs.get(x.parent) === y.parent;
  const [px, py, pw, ph] = together ? carried(a.box, x.parent.piece.box, y.parent.piece.box) : [a.box.x, a.box.y, a.box.w, a.box.h];
  const at = near(px ?? 0, b.box.x) && near(py ?? 0, b.box.y);
  // A table is as large as its rows and columns are, which are compared by themselves.
  return at && (a.kind === "table" || (near(pw ?? 0, b.box.w) && near(ph ?? 0, b.box.h)));
}

const PROPERTIES: ReadonlySet<string> = new Set(["spPr", "grpSpPr"]);
/** What a piece's own properties hold that says how it may be edited, or nothing. */
const UNSAID: ReadonlySet<string> = new Set(["ph", "spLocks", "picLocks", "grpSpLocks", "cxnSpLocks", "graphicFrameLocks", "custDataLst"]);

/** The parts a diagram, an object or ink draws from, each said by what it holds. */
function heldSaid(x: Sheet, p: PieceModel): string {
  const doc = x.side.s.doc;
  return (p.kept?.parts ?? [])
    .map((part) => {
      if (packagePart(doc, part)?.xml == null) return bytesKey(doc, part);
      return p.kind === "smartart" && !/data\d*\.xml$/u.test(part) ? "" : canon(x.side.spelling(part), x.side.tokens(part).root);
    })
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
          else say("marks", childElements(t, c).length === 0 ? null : canon(s, c).replace("<a:extLst></>", ""));
        }
    }
  }
  if (piece.table !== null) stated.delete("line");
  if (piece.hidden) stated.set("hidden", "hidden");
  say("altTitle", piece.altTitle);
  if (!ctx.rewritten) {
    say("name", piece.name);
    say("placeholder", piece.placeholder === null ? null : `${piece.placeholder.type} ${piece.placeholder.idx}`);
  }
  if (piece.kind === "smartart") say("diagram", ctx.rewritten ? diagramWords(x.side, piece) : heldSaid(x, piece));
  else if (piece.kept !== null && piece.kind !== "chart") say("object", heldSaid(x, piece));
  return { stated, seen: x.slide === null ? new Map() : shapeSeen(x.side.s, x.slide, piece) };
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
  const list = ctx.rewritten ? null : listSaid({ side: x.side, part: x.part, slide: x.slide, at: { piece: at.path }, body: piece.text });
  if (list !== null) stated.set("listStyle", list);
  return { stated, seen: x.slide === null ? new Map() : bodySeen(x.side.s, x.slide, piece, ctx.rewritten) };
}

function comparePieces(ctx: Ctx, x: Sheet, y: Sheet, p: PieceAt, q: PieceAt, pairs: ReadonlyMap<PieceAt, PieceAt>, moved: PieceDiff["moved"], names: readonly [(id: number) => string, (id: number) => string]): PieceDiff {
  const [a, b] = [p.piece, q.piece];
  const text = a.text === null || b.text === null ? null : ([a.text, b.text] as const);
  const table = a.table === null || b.table === null ? null : ([a.table, b.table] as const);
  return {
    a: p,
    b: q,
    moved,
    place: !samePlace(p, q, pairs),
    alt: (a.alt ?? "").trim() !== (b.alt ?? "").trim(),
    props: [
      ...ctx.differing("box", pieceProperties(ctx, x, p, names[0]), pieceProperties(ctx, y, q, names[1])),
      ...ctx.differing("body", bodyProperties(ctx, x, p), bodyProperties(ctx, y, q)),
    ],
    body:
      text === null
        ? null
        : compareBodies(
            ctx,
            { side: x.side, part: x.part, slide: x.slide, at: { piece: p.path }, body: text[0] },
            { side: y.side, part: y.part, slide: y.slide, at: { piece: q.path }, body: text[1] },
          ),
    table:
      table === null
        ? null
        : compareTables(ctx, { side: x.side, slide: x.slide, path: p.path, piece: a, table: table[0] }, { side: y.side, slide: y.slide, path: q.path, piece: b, table: table[1] }),
    chart: compareCharts(ctx, a, b),
  };
}

const bodyDiffers = (d: BodyDiff | null): boolean => d !== null && (d.gone.length > 0 || d.added.length > 0 || d.pairs.some((k) => k.moved || k.regions.length + k.looks.length + k.props.length > 0));
const tableDiffers = (d: TableDiff | null): boolean =>
  d !== null &&
  (d.cells.length + d.props.length + d.widths.length + d.heights.length > 0 || [d.rows, d.cols].some((l) => l.gone.length + l.added.length + l.moved.size > 0));
const differs = (d: PieceDiff): boolean =>
  d.moved !== null || d.place || d.alt || d.props.length > 0 || bodyDiffers(d.body) || tableDiffers(d.table) || d.chart !== null;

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
export function idNames(pairs: ReadonlyMap<PieceAt, PieceAt>, xs: readonly PieceAt[], ys: readonly PieceAt[]): readonly [(id: number) => string, (id: number) => string] {
  const [a, b] = [new Map<number, string>(), new Map<number, string>()];
  xs.forEach((x, k) => {
    a.set(x.piece.fileId, `#${k}`);
    const y = pairs.get(x);
    if (y !== undefined) b.set(y.piece.fileId, `#${k}`);
  });
  ys.forEach((y) => b.has(y.piece.fileId) || b.set(y.piece.fileId, `new ${y.piece.name}`));
  return [(id) => a.get(id) ?? "none", (id) => b.get(id) ?? "none"];
}

export function compareSheets(ctx: Ctx, x: Sheet, y: Sheet): SheetDiff {
  const [xs, ys] = [piecesIn(x.pieces), piecesIn(y.pieces)];
  const pairs = pairPieces(ctx.a, ctx.b, xs, ys, !ctx.rewritten);
  const off = reordered(pairs);
  const names = idNames(pairs, xs, ys);
  const movedOf = (p: PieceAt, q: PieceAt): PieceDiff["moved"] => {
    const together = p.parent === null ? q.parent === null : q.parent !== null && pairs.get(p.parent) === q.parent;
    return !together ? "group" : off.has(p) ? "order" : null;
  };
  const taken = new Set(pairs.values());
  return {
    pairs,
    pieces: [...pairs]
      .sort(([p], [q]) => xs.indexOf(p) - xs.indexOf(q))
      .map(([p, q]) => comparePieces(ctx, x, y, p, q, pairs, movedOf(p, q), names))
      .filter(differs),
    gone: xs.filter((p) => !pairs.has(p)),
    added: ys.filter((q) => !taken.has(q)),
  };
}

export { bodyDiffers };
