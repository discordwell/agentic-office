// The pieces of one slide of theirs brought onto the slide it is in now: boxes both have merged property by property,
// those theirs put in carried over behind the one they stand behind, those it took out taken out with what moves them,
// those it moved, grouped or sent forward moved. A master or a layout is merged the same way.
import type { SlideKey } from "@agentic-office/types";
import type { Act, Place } from "../deck-compare/acts.ts";
import type { PropDiff } from "../deck-compare/ctx.ts";
import { piecesIn, wordsIn, type PieceAt } from "../deck-compare/pair-pieces.ts";
import { canon } from "../deck-compare/canon.ts";
import { chartPart } from "../deck-compare/chart.ts";
import { bodyDiffers, heldSaid, shiftOf, type PieceDiff, type Sheet, type SheetDiff } from "../deck-compare/pieces.ts";
import { BODY, PICTURE, SHAPE, type Bag } from "../deck-compare/stated.ts";
import { looksOf, rowOf, type BodyAt, type BodyDiff } from "../deck-compare/text.ts";
import type { PieceModel } from "../pml/index.ts";
import type { Xfrm } from "../pml/model.ts";
import { attr, descendants, isEl, MC, P } from "../pml/xml.ts";
import { childElements, elementRange, localName, tagName } from "../xml/access.ts";
import { escapeAttribute } from "../xml/escape.ts";
import { mergeBody, ownActs, type BodyActs, sourceOf } from "./body.ts";
import { mergeChart, type ChartAsk } from "./chart.ts";
import { wordsAsked, type DiagramAsk } from "./diagrams.ts";
import { childNamed, elAt, withKeys, writeEl, type PartEdit } from "./edit.ts";
import { innerPlane, ownPlace, planeOf, type Plane } from "../deck-compare/plane.ts";
import { behindOwn, isInPlace, orderIn, type Merge } from "./merge.ts";
import { hasWords, wroteInPiece } from "./wrote.ts";
import { mergeTable } from "./table.ts";
import { wantedKeys } from "./words.ts";
import type { El } from "../deck-write/el.ts";

/** What a slide's merge leaves for its movements: its shapes' ids in theirs by those in now, and the ids that left. */
export interface ShapeIds {
  /** By a shape's id in now: where each paragraph of theirs stands there once the bodies are merged; absent where they count alike. */
  readonly paragraphs: ReadonlyMap<number, ReadonlyMap<number, number>>;
  readonly toNow: ReadonlyMap<number, number>;
  readonly gone: ReadonlySet<number>;
}
export interface SheetMerged extends ShapeIds {
  /** Theirs' ids of the pieces that came over with it. */
  readonly came: ReadonlySet<number>;
  readonly charts: readonly ChartAsk[];
  readonly diagrams: readonly DiagramAsk[];
}

const PICTURE_KEYS: ReadonlySet<string> = new Set(["image", "crop", "tile", "stretch"]);
/** Keys of what stands in a piece's own names and not in its look. */
const NAMED_KEYS: ReadonlySet<string> = new Set(["hidden", "altTitle", "name", "link", "hoverLink", "marks", "placeholder", "from", "to", "style", "diagram", "object"]);

const pathOf = (p: PieceAt): string => p.path.join(".");

/** The child of a piece that holds its look: p:spPr, or a group's p:grpSpPr. */
const lookOf = (e: Pick<PartEdit, "t">, el: number): number | undefined => childElements(e.t, el).find((c) => /^(?:spPr|grpSpPr)$/u.test(localName(tagName(e.t, c))));
/** Its p:cNvPr, and beside it the properties of its kind. */
function nonVisual(t: PartEdit["t"], el: number): { readonly nv: number | undefined; readonly cNvPr: number | undefined } {
  const nv = childElements(t, el).find((c) => /^nv\w+Pr$/u.test(localName(tagName(t, c))));
  return { nv, cNvPr: nv === undefined ? undefined : childNamed(t, nv, "cNvPr") };
}
/** Its a:xfrm, or a table's or chart's p:xfrm. */
function xfrmOf(t: PartEdit["t"], el: number): number | undefined {
  const pr = lookOf({ t }, el);
  return pr === undefined ? childNamed(t, el, "xfrm") : childNamed(t, pr, "xfrm");
}

/** A place counted in one group as another counts it. */
function inPlane(x: Xfrm, from: Plane, to: Plane): Xfrm {
  const [sx, sy] = [from.kx / (to.kx || 1), from.ky / (to.ky || 1)];
  const at = (v: number, a: number, k: number, b: number, l: number): number => Math.round((a + k * v - b) / (l || 1));
  return { ...x, x: at(x.x, from.x, from.kx, to.x, to.kx) as Xfrm["x"], y: at(x.y, from.y, from.ky, to.y, to.ky) as Xfrm["y"], cx: Math.round(x.cx * sx) as Xfrm["cx"], cy: Math.round(x.cy * sy) as Xfrm["cy"] };
}

type Part = "at" | "size" | "turn" | "mirror";
const PARTS: readonly Part[] = ["at", "size", "turn", "mirror"];
const same = (part: Part, a: Xfrm, b: Xfrm, by: number): boolean => {
  const near = (x: number, y: number): boolean => Math.abs(x - y) <= by;
  if (part === "at") return near(a.x, b.x) && near(a.y, b.y);
  if (part === "size") return near(a.cx, b.cx) && near(a.cy, b.cy);
  return part === "turn" ? Math.abs(a.rot - b.rot) < 0.05 : a.flipH === b.flipH && a.flipV === b.flipV;
};

function placeXml(x: Xfrm, tag: string): string {
  const attrs = [x.rot === 0 ? "" : ` rot="${Math.round(x.rot * 60_000)}"`, x.flipH ? ' flipH="1"' : "", x.flipV ? ' flipV="1"' : ""].join("");
  const child = x.child === null ? "" : `<a:chOff x="${x.child.x}" y="${x.child.y}"/><a:chExt cx="${x.child.cx}" cy="${x.child.cy}"/>`;
  return `<${tag}${attrs}><a:off x="${x.x}" y="${x.y}"/><a:ext cx="${x.cx}" cy="${x.cy}"/>${child}</${tag}>`;
}

/** What stands in other parts than the piece's own: a chart's figures and look, a diagram's or an object's content. */
function insideSaid(s: Sheet, p: PieceModel): string {
  const chart = chartPart(p);
  const own = chart === null ? p.kind === "smartart" || p.kind === "ole" ? heldSaid(s, p) : "" : canon(s.side.spelling(chart), s.side.tokens(chart).root);
  return own + p.children.map((c) => insideSaid(s, c)).join("");
}

class SheetMerge {
  readonly m: Merge;
  readonly t: SheetDiff;
  readonly n: SheetDiff | null;
  readonly base: Sheet;
  readonly theirs: Sheet;
  readonly now: Sheet;
  readonly slide: number | null;
  readonly key: SlideKey | null;
  readonly e: PartEdit;
  readonly charts: ChartAsk[] = [];
  readonly diagrams: DiagramAsk[] = [];
  readonly gone = new Set<number>();
  readonly came = new Set<number>();
  readonly paragraphs = new Map<number, ReadonlyMap<number, number>>();
  /** Theirs' ids of the pieces that now has, and of those that came over. */
  readonly ids = new Map<number, number>();
  /** Now's own new pieces that theirs has too, by their places there. */
  readonly #twins = new Map<string, PieceAt>();
  /** Theirs' pieces that came back, by their places there. */
  readonly #returned = new Set<string>();
  /** Elements of now that left their place, by their tokens. */
  readonly #cut = new Set<number>();
  readonly #nowAt: ReadonlyMap<string, PieceAt>;
  readonly #ownDiff: ReadonlyMap<string, PieceDiff>;
  /** The base's piece that each of theirs is, by its place there. */
  readonly #back: ReadonlyMap<string, PieceAt>;
  #top: number;

  constructor(m: Merge, t: SheetDiff, n: SheetDiff | null, base: Sheet, theirs: Sheet, now: Sheet, slide: number | null, key: SlideKey | null) {
    this.m = m;
    this.t = t;
    this.n = n;
    this.base = base;
    this.theirs = theirs;
    this.now = now;
    this.slide = slide;
    this.key = key;
    this.e = m.edit(now.part);
    this.#nowAt = n === null ? new Map(piecesIn(now.pieces).map((p) => [pathOf(p), p] as const)) : new Map([...n.pairs].map(([a, b]) => [pathOf(a), b] as const));
    this.#ownDiff = new Map((n?.pieces ?? []).map((d) => [pathOf(d.a), d] as const));
    this.#back = new Map([...t.pairs].map(([a, b]) => [pathOf(b), a] as const));
    const all = descendants(this.e.t, this.e.t.root, "cNvPr", P).map((c) => Number(attr(this.e.t, c, "id") ?? 0));
    this.#top = Math.max(1, ...all);
    for (const [a, b] of t.pairs) {
      const to = this.nowOf(a);
      if (to !== null) this.ids.set(b.piece.fileId, to.piece.fileId);
    }
  }

  /** New comments, of theirs on what now took out, and of now on what theirs took out: what they are on stays. */
  keepFor(remarks: readonly (Remark & { readonly act: Act })[], own: readonly Remark[]): void {
    this.#remarks = own;
    const byId = new Map(piecesIn(this.theirs.pieces).map((q) => [q.piece.fileId, q] as const));
    for (const { on, text, act } of remarks) {
      const q = byId.get(on[0] ?? -1);
      const a = q === undefined ? undefined : this.#back.get(pathOf(q));
      if (q === undefined || a === undefined || this.nowOf(a) !== null) continue;
      const back = this.#goneWith({ a, b: q });
      // What now has still of a group stands by itself, and the comment is on the slide.
      if (piecesIn(back.a.piece.children, back.a).some((x) => this.nowOf(x) !== null)) continue;
      this.m.clash(act, null, "theirs", { comments: [text] });
      this.#bringBack(back.b);
    }
  }
  #remarks: readonly Remark[] = [];

  nowOf(a: PieceAt): PieceAt | null {
    return this.#nowAt.get(pathOf(a)) ?? null;
  }
  own(a: PieceAt): PieceDiff | null {
    return this.#ownDiff.get(pathOf(a)) ?? null;
  }
  place(p: PieceAt, unit: Place["unit"] = "box"): Place {
    return { slide: this.slide, unit, path: p.path };
  }

  run(): void {
    for (const d of this.t.pieces) this.merge(d);
    const news = this.t.added.filter((q) => {
      const act = this.m.act(q, "added");
      return act !== null && !this.#has(q) && this.m.carried.goes(act);
    });
    // Every new piece's id is known before any connector or movement names it.
    for (const q of news)
      for (const p of [q, ...piecesIn(q.piece.children, q)]) {
        this.#name(p);
        if (!this.#back.has(pathOf(p))) this.came.add(p.piece.fileId);
      }
    // What theirs put in and what it moved goes to its place in the order it has there, each behind the one before.
    const placed = [...news.map((q) => ({ at: q, set: () => this.put(q, this.#whole(q)) })), ...this.t.pieces.filter((d) => d.moved !== null).map((d) => ({ at: d.b, set: () => this.move(d) }))];
    const before = (x: PieceAt, y: PieceAt): number => {
      const k = x.path.findIndex((n, i) => n !== y.path[i]);
      return k < 0 ? x.path.length - y.path.length : (x.path[k] ?? 0) - (y.path[k] ?? -1);
    };
    for (const p of placed.sort((x, y) => before(x.at, y.at))) p.set();
    for (const p of this.t.gone) if (this.m.act(p, "gone") !== null) this.remove(p);
    this.countOwn();
  }

  /** Whether now put in the same piece by itself, as when this join was made before: each of now's is one of theirs. */
  #has(q: PieceAt): boolean {
    if (this.#twins.has(pathOf(q))) return true;
    const taken = new Set(this.#twins.values());
    const twin = this.#twinOf(q, (this.n?.added ?? []).filter((p) => !taken.has(p)));
    if (twin !== undefined) this.#twins.set(pathOf(q), twin);
    return twin !== undefined;
  }
  #twinOf(q: PieceAt, news: readonly PieceAt[]): PieceAt | undefined {
    // A group is the same one where the same boxes of the base are in it.
    const members = (at: PieceAt, baseOf: (p: PieceAt) => PieceAt | undefined): string => piecesIn(at.piece.children, at).flatMap((p) => baseOf(p)?.path.join(".") ?? []).sort().join(" ");
    const inQ = members(q, (p) => {
      const a = this.#back.get(pathOf(p));
      return a === undefined || this.nowOf(a) === null ? undefined : a;
    });
    if (q.piece.kind === "group" && inQ !== "") {
      const own = new Map([...(this.n?.pairs ?? [])].map(([a, b]) => [pathOf(b), a] as const));
      return news.find((g) => g.piece.kind === "group" && members(g, (p) => own.get(pathOf(p))) === inQ);
    }
    const bare = (s: Sheet, p: PieceAt): string => canon(s.side.spelling(s.part), p.piece.src.token).replace(/<(p:cNvPr|a:stCxn|a:endCxn) ([^>]*?)\bid=\d+/gu, "<$1 $2") + insideSaid(s, p.piece);
    return news.find((p) => bare(this.now, p) === bare(this.theirs, q));
  }

  /** Theirs' id for a new shape where now has none of it, else one above all. */
  #name(q: PieceAt): void {
    if (this.#back.has(pathOf(q))) return;
    const own = q.piece.fileId;
    const isFree = !descendants(this.e.t, this.e.t.root, "cNvPr", P).some((c) => Number(attr(this.e.t, c, "id")) === own) && ![...this.ids.values()].includes(own);
    this.ids.set(own, isFree ? own : ++this.#top);
    this.#top = Math.max(this.#top, own);
  }

  /** A piece of theirs with its members, as it can stand in now: a member that now has is now's own, in theirs' place. */
  #whole(q: PieceAt): string {
    const tt = this.theirs.side.tokens(this.theirs.part);
    // With what stands round it, as the drawing beside an equation for a program that knows none.
    const range = (p: PieceAt): { readonly from: number; readonly to: number } => elementRange(tt, outer(tt, p.piece.src.token));
    const { from } = range(q);
    let xml = "";
    let at = from;
    const inside = (p: PieceAt): void => {
      for (const c of piecesIn(p.piece.children, p).filter((x) => x.parent === p)) {
        const a = this.#back.get(pathOf(c));
        if (a === undefined) {
          inside(c);
          continue;
        }
        xml += tt.source.slice(at, range(c).from);
        at = range(c).to;
        const to = this.nowOf(a);
        const d = this.t.pieces.find((x) => pathOf(x.b) === pathOf(c));
        if (to !== null && d !== undefined && !this.#cut.has(to.piece.src.token) && this.m.act(d, "moved") !== null) {
          this.#placeIn(d, to, planeOf(c.parent));
          this.#cut.add(to.piece.src.token);
          xml += `\u0001${this.e.cut(outer(this.e.t, to.piece.src.token))}\u0002`;
        }
      }
    };
    inside(q);
    xml += tt.source.slice(at, range(q).to);
    // What is now's own already reads as now does; only what is theirs is carried.
    const parts = xml.split(/(\u0001[^\u0002]*\u0002)/u);
    const theirs = parts.filter((p) => !p.startsWith("\u0001")).join("\u0003");
    const carried = this.m.carrier.markup(this.#renamed(theirs), this.theirs.part, this.now.part).split("\u0003");
    let k = 0;
    return parts.map((p) => (p.startsWith("\u0001") ? p.slice(1, -1) : (carried[k++] ?? ""))).join("");
  }

  /** Markup of theirs whose shapes go by the ids they have in now. */
  #renamed(xml: string): string {
    const id = (v: string): string => String(this.ids.get(Number(v)) ?? v);
    return xml.replace(/(<p:cNvPr id=")(\d+)"/gu, (_, a: string, v: string) => `${a}${id(v)}"`).replace(/(<a:(?:stCxn|endCxn)\b[^>]*?\bid=")(\d+)"/gu, (_, a: string, v: string) => `${a}${id(v)}"`);
  }

  /** Sets markup where a piece of theirs stands: in the same group, right before the nearest one behind it that is there too. */
  put(q: PieceAt, xml: string): void {
    const { t } = this.e;
    const parentBase = q.parent === null ? null : (this.#back.get(pathOf(q.parent)) ?? null);
    const parent = parentBase === null ? null : this.nowOf(parentBase);
    const siblings = piecesIn(q.parent?.piece.children ?? this.theirs.pieces, q.parent).filter((p) => p.path.length === q.path.length);
    const last = q.path.at(-1) ?? 0;
    const known = siblings.map((s) => {
      const a = this.#back.get(pathOf(s));
      return a === undefined ? null : { a, to: this.nowOf(a) };
    });
    const tree_ = parent?.piece.src.token ?? descendants(t, t.root, "spTree", P)[0] ?? t.root;
    // In front of all that both know there: in front of all here.
    if (known.slice(last + 1).every((x) => x === null) && known.slice(0, last).some((x) => x !== null)) {
      const list = childNamed(t, tree_, "extLst");
      if (list === undefined) this.e.append(tree_, xml);
      else this.e.before(list, xml);
      return;
    }
    // One that now itself sent elsewhere says little of the place, and is asked last.
    const before = known.slice(0, last).reverse();
    for (const x of [...before.filter((y) => y !== null && this.own(y.a)?.moved == null), ...before]) {
      const to = x?.to ?? null;
      if (x === null || to === null || this.#cut.has(to.piece.src.token) || (to.parent === null) !== (parent === null)) continue;
      // Behind those that now put in there too.
      const beside = (p: PieceAt, k: number): string => [...p.path.slice(0, -1), k].join(".");
      const own = (ps: readonly PieceAt[] | undefined, p: PieceAt): number[] => (ps ?? []).flatMap((y) => (pathOf(y) === beside(p, y.path.at(-1) ?? 0) ? [y.path.at(-1) ?? 0] : []));
      const at = behindOwn(x.a.path.at(-1) ?? 0, to.path.at(-1) ?? 0, { gone: own(this.n?.gone, x.a), added: own(this.n?.added, to) });
      const behind = (this.n?.added ?? []).find((y) => pathOf(y) === beside(to, at)) ?? to;
      this.e.after(outer(t, behind.piece.src.token), xml);
      return;
    }
    const head = childNamed(t, tree_, "grpSpPr");
    if (head === undefined) this.e.append(tree_, xml);
    else this.e.after(head, xml);
  }

  /** A piece that goes into another group, or out of one, stays where it is on the slide, but for what theirs moved. */
  #placeIn(d: PieceDiff, to: PieceAt, plane: Plane): void {
    const from = d.place ? inPlane(ownPlace(d.b.piece), planeOf(d.b.parent), plane) : inPlane(ownPlace(to.piece), planeOf(to.parent), plane);
    this.setPlace(to, from, PARTS);
  }

  /** Whether now has the piece before and behind the same ones of its group as theirs has. */
  #standsAsTheirs(d: PieceDiff): boolean {
    if (this.n === null) return false;
    const [of, last] = [(p: PieceAt): string => (p.parent === null ? "" : pathOf(p.parent)), (p: PieceAt): number => p.path.at(-1) ?? 0];
    const among = (pairs: ReadonlyMap<PieceAt, PieceAt>): number[] => {
      const group = [...pairs].find(([a]) => pathOf(a) === pathOf(d.a))?.[1];
      return orderIn([...pairs].flatMap(([a, b]) => (group !== undefined && of(a) === of(d.a) && of(b) === of(group) ? [[last(a), last(b)] as const] : [])));
    };
    return isInPlace(last(d.a), among(this.t.pairs), among(this.n.pairs));
  }

  move(d: PieceDiff): void {
    const [act, to] = [this.m.act(d, "moved"), this.nowOf(d.a)];
    if (act === null || to === null || this.#cut.has(to.piece.src.token)) return;
    // A group of theirs that did not come over takes nothing in.
    if (d.b.parent !== null && !this.#back.has(pathOf(d.b.parent))) return;
    if (d.moved === "order" && this.#standsAsTheirs(d)) return;
    if (this.own(d.a)?.moved != null && !this.m.clash(act, this.place(to))) return;
    if (d.moved === "group") {
      const from = d.b.parent === null ? null : (this.#back.get(pathOf(d.b.parent)) ?? null);
      this.#placeIn(d, to, planeOf(from === null ? null : this.nowOf(from)));
    }
    const el = outer(this.e.t, to.piece.src.token);
    this.#cut.add(to.piece.src.token);
    this.put(d.b, this.e.cut(el));
  }

  remove(p: PieceAt): void {
    const [act, to] = [this.m.act(p, "gone"), this.nowOf(p)];
    if (act !== null && act.kind !== "moved" && to === null && this.base.slide !== null) this.m.carried.takenOut(act, this.m.rule.a.s.deck.slides.indexOf(this.base.slide), p);
    if (act === null || to === null || this.#cut.has(to.piece.src.token) || !this.m.carried.goes(act)) return;
    // Members that theirs took out of the group first are no part of what goes.
    const stays = (x: PieceAt): boolean => [...this.t.pairs.keys()].some((a) => pathOf(a) === pathOf(x));
    const changed = [p, ...piecesIn(p.piece.children, p).filter((x) => !stays(x))].some((x) => this.own(x) !== null && !(x === p && p.piece.children.length > 0 && this.own(x)?.props.length === 0));
    // What now put in a group goes with the group.
    const news = (this.n?.added ?? []).filter((x) => x.path.length > to.path.length && to.path.every((k, at) => x.path[at] === k));
    const did = [p, ...piecesIn(p.piece.children, p)].flatMap((x) => (stays(x) ? [] : (this.own(x) ?? [])));
    const inside = new Set([to, ...piecesIn(to.piece.children, to)].map((x) => x.piece.fileId));
    const remarks = this.#remarks.filter((r) => inside.has(r.on[0] ?? -1)).map((r) => r.text);
    const wrote = remarks.length > 0 || news.some(hasWords) || did.some(wroteInPiece);
    // What goes to another slide is decided already.
    if (act.kind !== "moved" && (changed || news.length > 0 || wrote) && !this.m.clash(act, this.place(to), wrote ? "now" : null, { comments: remarks })) return;
    for (const x of [to, ...piecesIn(to.piece.children, to)]) if (!this.#cut.has(x.piece.src.token)) this.gone.add(x.piece.fileId);
    this.#cut.add(to.piece.src.token);
    this.e.cut(outer(this.e.t, to.piece.src.token));
  }

  /** What now took out with a piece: the piece, or the outermost group round it that is gone too. */
  #goneWith({ a, b }: Pick<PieceDiff, "a" | "b">): { readonly a: PieceAt; readonly b: PieceAt } {
    let [found, at] = [{ a, b }, b.parent];
    for (; at !== null; at = at.parent) {
      const was = this.#back.get(pathOf(at));
      if (was !== undefined && this.nowOf(was) === null) found = { a: was, b: at };
    }
    return found;
  }

  /** A piece that now took out set in again as theirs has it, with all that is in it, once. */
  #bringBack(q: PieceAt): void {
    if (this.#returned.has(pathOf(q))) return;
    this.#returned.add(pathOf(q));
    for (const p of [q, ...piecesIn(q.piece.children, q)]) this.ids.set(p.piece.fileId, ++this.#top);
    this.put(q, this.m.carrier.markup(this.#renamed(sourceOf(this.theirs, outer(this.theirs.side.tokens(this.theirs.part), q.piece.src.token))), this.theirs.part, this.now.part));
  }

  merge(d: PieceDiff): void {
    const to = this.nowOf(d.a);
    const part = (name: string): Act | null => this.m.act(d, name);
    if (to === null) {
      // Now took the piece out: what theirs did to it has nowhere to go.
      const acts = this.m.actsIn(d);
      if (this.#has(d.b)) return;
      const back = this.#goneWith(d);
      // A group whose boxes now has still, by themselves: it cannot come back round them.
      if (piecesIn(back.a.piece.children, back.a).some((x) => this.nowOf(x) !== null)) {
        for (const a of acts) this.m.lost(a);
        return;
      }
      const wrote = wroteInPiece(d) && acts.some((a) => a.kind === "text" || a.kind === "added") ? "theirs" : null;
      if (acts.map((a) => this.m.clash(a, null, wrote)).includes(true)) this.#bringBack(back.b);
      return;
    }
    const own = this.own(d.a);
    if (d.place) this.mergePlace(d, own, to, part("place"));
    const format = part("format");
    const isDiagram = (p: PropDiff): boolean => p.key === "box diagram";
    const keys = wantedKeys(this.m, format, d.props.filter((p) => !p.key.startsWith("table ") && !(isDiagram(p) && d.diagram !== null)), own?.props ?? [], this.place(to));
    const words = part("diagram");
    const reworded = words === null || this.key === null || own?.diagram == null ? null : wordsAsked(this.m, words, this.key, [d.a.piece, d.b.piece, to.piece], this.place(to));
    if (reworded !== null) this.diagrams.push(reworded);
    else if (d.diagram !== null) for (const key of wantedKeys(this.m, words, d.props.filter(isDiagram), own?.props ?? [], this.place(to))) keys.add(key);
    // What a box takes from its style and what it states itself make one look: with the style come both.
    if (keys.has("style")) for (const key of ["fill", "line", "effects"]) if (!(own?.props ?? []).some((p) => p.key === `box ${key}`)) keys.add(key);
    if (keys.size > 0) this.setLooks(d, to, keys);
    if (d.alt) this.mergeAlt(d, own, to, part("alt"));
    this.mergeInside(d, own, to, format, ["style", "placeholder", "listStyle"].some((k) => keys.has(k)));
    const ask = d.chart === null ? null : mergeChart(this.m, d.chart, own?.chart ?? null, format, to, this.key, (unit) => this.place(to, unit));
    if (ask !== null) this.charts.push(ask);
  }

  mergeAlt(d: PieceDiff, own: PieceDiff | null, to: PieceAt, act: Act | null): void {
    const { cNvPr } = nonVisual(this.e.t, to.piece.src.token);
    if (act === null || cNvPr === undefined || (own?.alt === true && own.b.piece.alt === d.b.piece.alt) || (own?.alt === true && !this.m.clash(act, this.place(to, "alt")))) return;
    this.e.attribute(cNvPr, "descr", d.b.piece.alt === null ? null : escapeAttribute(d.b.piece.alt, '"'));
  }

  mergePlace(d: PieceDiff, own: PieceDiff | null, to: PieceAt, act: Act | null): void {
    if (act === null) return;
    if (this.m.rule.rewritten && to.piece.kind === "group") {
      // That program draws the frame of a group anew round what is in it: what a hand did is how far all of it went.
      const [[dx, dy], n, up] = [shiftOf(d.a, d.b), ownPlace(to.piece), planeOf(to.parent)];
      if (own?.place !== true || this.m.clash(act, this.place(to))) this.setPlace(to, { ...n, x: Math.round(n.x + dx / (up.kx || 1)) as Xfrm["x"], y: Math.round(n.y + dy / (up.ky || 1)) as Xfrm["y"] }, ["at"]);
      return;
    }
    const [plane, planeTheirs] = [planeOf(to.parent), planeOf(d.b.parent)];
    const by = this.m.rule.rewritten ? 18_000 : 800;
    const n = ownPlace(to.piece);
    if (to.piece.kind === "group") {
      this.#mergeGroup(d, own, to, act);
      return;
    }
    // Base, theirs and now, each as now's own group counts it. In one group of a program that keeps its count they are
    // counted alike.
    const isOne = !this.m.rule.rewritten && d.moved !== "group" && own?.moved !== "group";
    const b = isOne ? ownPlace(d.a.piece) : inPlane(ownPlace(d.a.piece), planeOf(d.a.parent), plane);
    const t = isOne ? ownPlace(d.b.piece) : inPlane(ownPlace(d.b.piece), planeTheirs, plane);
    const isTogether = to.parent !== null && this.own(d.a.parent ?? d.a)?.place === true;
    const base = isTogether ? n : b;
    const parts = PARTS.filter((p) => !same(p, b, t, by)).filter((p) => {
      if (own?.place !== true || same(p, base, n, by)) return true;
      return !same(p, t, n, by) && this.m.clash(act, this.place(to));
    });
    if (d.b.piece.boxFrom !== "slide" && d.b.piece.placeholder !== null) {
      const x = xfrmOf(this.e.t, to.piece.src.token);
      if (x !== undefined && parts.length > 0) this.e.cut(x);
      return;
    }
    this.setPlace(to, t, parts);
  }

  /** Lays now's group as theirs lies, whatever frame either has: what is in it goes along. */
  #mergeGroup(d: PieceDiff, own: PieceDiff | null, to: PieceAt, act: Act): void {
    const [b, t, n] = [ownPlace(d.a.piece), ownPlace(d.b.piece), ownPlace(to.piece)];
    if (own?.place === true && !this.m.clash(act, this.place(to))) return;
    const frame = n.child ?? { x: n.x, y: n.y, cx: n.cx, cy: n.cy };
    const q = innerPlane(t);
    const whole = (v: number): Xfrm["x"] => Math.round(v) as Xfrm["x"];
    const x = { ...t, x: whole(q.x + q.kx * frame.x), y: whole(q.y + q.ky * frame.y), cx: whole(q.kx * frame.cx), cy: whole(q.ky * frame.cy) };
    this.setPlace(to, x, PARTS.filter((p) => p === "at" || p === "size" || !same(p, b, t, 0)));
  }

  /** Gives a piece of now these parts of a place, counted as its own group does. */
  setPlace(to: PieceAt, x: Xfrm, parts: readonly Part[]): void {
    if (parts.length === 0) return;
    const { t } = this.e;
    const [n, has] = [ownPlace(to.piece), (p: Part): boolean => parts.includes(p)];
    const made: Xfrm = {
      ...(has("at") ? { x: x.x, y: x.y } : { x: n.x, y: n.y }),
      ...(has("size") ? { cx: x.cx, cy: x.cy } : { cx: n.cx, cy: n.cy }),
      rot: has("turn") ? x.rot : n.rot,
      flipH: has("mirror") ? x.flipH : n.flipH,
      flipV: has("mirror") ? x.flipV : n.flipV,
      child: n.child ?? (to.piece.kind === "group" ? { x: n.x, y: n.y, cx: n.cx, cy: n.cy } : null),
    };
    const el = xfrmOf(t, to.piece.src.token);
    const look = lookOf(this.e, to.piece.src.token);
    const xml = placeXml(made, look === undefined ? "p:xfrm" : "a:xfrm");
    if (el !== undefined) this.e.replace(el, xml);
    else if (look !== undefined) this.#asFirst(look, xml);
  }

  /** Gives a piece of now the looks of theirs that these keys name. */
  setLooks(d: PieceDiff, to: PieceAt, keys: ReadonlySet<string>): void {
    const { t } = this.e;
    const tt = this.theirs.side.tokens(this.theirs.part);
    const [el, el2] = [to.piece.src.token, d.b.piece.src.token];
    const carried = (xml: string): string => this.m.carrier.markup(this.#renamed(xml), this.theirs.part, this.now.part);
    const inBag = (own: number | undefined, theirs: number | undefined, bag: Bag, names: ReadonlySet<string>): void => {
      if (own === undefined || names.size === 0) return;
      this.#replaceKeeping(own, withKeys(elAt(t, own, tagName(t, own)), bag, names, { t: tt, el: theirs }, carried));
    };
    const looks = new Set([...keys].filter((k) => !PICTURE_KEYS.has(k) && !NAMED_KEYS.has(k) && !this.isBody(k, d.props)));
    inBag(lookOf(this.e, el), lookOf({ t: tt }, el2), SHAPE, looks);
    inBag(childNamed(t, el, "blipFill"), childNamed(tt, el2, "blipFill"), PICTURE, new Set([...keys].filter((k) => PICTURE_KEYS.has(k))));
    if (keys.has("placeholder")) {
      // What a box is to its layout.
      const [own, theirs] = [nonVisual(t, el).nv, nonVisual(tt, el2).nv];
      const [pr, pr2] = [own === undefined ? undefined : childNamed(t, own, "nvPr"), theirs === undefined ? undefined : childNamed(tt, theirs, "nvPr")];
      if (pr !== undefined && pr2 !== undefined) this.swap(childNamed(t, pr, "ph"), childNamed(tt, pr2, "ph"), carried, (xml) => this.#asFirst(pr, xml));
    }
    const inBody = new Set([...keys].filter((k) => this.isBody(k, d.props)));
    const [body, body2] = [childNamed(t, el, "txBody"), childNamed(tt, el2, "txBody")];
    if (inBody.size > 0 && body !== undefined && body2 !== undefined) {
      if (inBody.delete("listStyle")) this.swap(childNamed(t, body, "lstStyle"), childNamed(tt, body2, "lstStyle"), carried, (xml) => this.e.after(childNamed(t, body, "bodyPr") ?? body, xml));
      const pr = childNamed(t, body, "bodyPr");
      if (inBody.size > 0 && pr !== undefined) this.e.replace(pr, writeEl(withKeys(elAt(t, pr, "a:bodyPr"), BODY, inBody, { t: tt, el: childNamed(tt, body2, "bodyPr") }, carried)));
    }
    if (keys.has("style")) this.swap(childNamed(t, el, "style"), childNamed(tt, el2, "style"), carried, (xml) => this.e.after(lookOf(this.e, el) ?? el, xml));
    if (keys.has("diagram") || keys.has("object")) this.swap(childNamed(t, el, "graphic"), childNamed(tt, el2, "graphic"), carried, () => undefined);
    this.setNames(d, to, keys, carried);
  }

  #asFirst(el: number, xml: string): void {
    const first = childElements(this.e.t, el)[0];
    if (first === undefined) this.e.append(el, xml);
    else this.e.before(first, xml);
  }

  /** An element with other properties, its a:xfrm as the edits so far have it. */
  #replaceKeeping(el: number, made: El): void {
    const x = childNamed(this.e.t, el, "xfrm");
    const place = x === undefined ? null : this.e.text(x);
    this.e.replace(el, writeEl({ ...made, kids: made.kids.map((k) => (k.local === "xfrm" && place !== null ? { ...k, xml: place } : k)) }));
  }

  isBody(key: string, props: readonly PropDiff[]): boolean {
    return props.some((p) => p.key === `body ${key}`) && !props.some((p) => p.key === `box ${key}`);
  }

  /** Theirs' element in the place of now's; `where` sets one in where now has none. */
  swap(own: number | undefined, theirs: number | undefined, carried: (xml: string) => string, where: (xml: string) => void): void {
    const tt = this.theirs.side.tokens(this.theirs.part);
    if (theirs === undefined) {
      if (own !== undefined) this.e.cut(own);
      return;
    }
    const { from, to } = elementRange(tt, theirs);
    const xml = carried(tt.source.slice(from, to));
    if (own === undefined) where(xml);
    else this.e.replace(own, xml);
  }

  /** Its name, whether it is hidden, its link, and what its connector is glued to. */
  setNames(d: PieceDiff, to: PieceAt, keys: ReadonlySet<string>, carried: (xml: string) => string): void {
    const { t } = this.e;
    const tt = this.theirs.side.tokens(this.theirs.part);
    const [own, theirs] = [nonVisual(t, to.piece.src.token), nonVisual(tt, d.b.piece.src.token)];
    if (own.cNvPr === undefined || theirs.cNvPr === undefined || own.nv === undefined || theirs.nv === undefined) return;
    for (const [key, name] of [["altTitle", "title"], ["hidden", "hidden"], ["name", "name"]] as const)
      if (keys.has(key)) {
        const v = attr(tt, theirs.cNvPr, name);
        this.e.attribute(own.cNvPr, name, v === undefined ? (name === "name" ? "" : null) : escapeAttribute(v, '"'));
      }
    for (const [key, name] of [["link", "hlinkClick"], ["hoverLink", "hlinkHover"], ["marks", "extLst"]] as const)
      if (keys.has(key)) {
        const cNvPr = own.cNvPr;
        this.swap(childNamed(t, cNvPr, name), childNamed(tt, theirs.cNvPr, name), carried, (xml) => this.e.append(cNvPr, xml));
      }
    const [glue, glue2] = [childNamed(t, own.nv, "cNvCxnSpPr"), childNamed(tt, theirs.nv, "cNvCxnSpPr")];
    if (glue !== undefined && glue2 !== undefined && (keys.has("from") || keys.has("to"))) this.swap(glue, glue2, carried, () => undefined);
  }

  /** Paragraphs that now alone put in or took out move the count of those that theirs' movements name. */
  countOwn(): void {
    for (const d of this.n?.pieces ?? []) {
      const { body } = d;
      if (body === null || body.gone.length + body.added.length === 0 || this.paragraphs.has(d.b.piece.fileId)) continue;
      const theirs = [...this.t.pairs].find(([a]) => pathOf(a) === pathOf(d.a))?.[1];
      if (theirs === undefined || this.t.pieces.some((x) => pathOf(x.a) === pathOf(d.a) && x.body !== null)) continue;
      this.paragraphs.set(d.b.piece.fileId, new Map(body.pairs.map((k) => [k.a, k.b] as const)));
    }
  }

  /** Words typed in a box that had no text body, or all of it taken out: the body comes or goes whole. */
  #mergeAlone(d: PieceDiff, body: BodyDiff, own: PieceDiff | null, to: PieceAt): void {
    const acts = this.m.actsInBody(body);
    if (acts.length === 0 || wordsIn(to.piece) === wordsIn(d.b.piece)) return;
    // Words that now wrote there stand against none, and beside others it is the caller's to say.
    const isWritten = own !== null && own.body !== null && bodyDiffers(own.body);
    const wrote = !isWritten || wordsIn(to.piece).trim() === "" ? null : wordsIn(d.b.piece).trim() === "" ? "now" : null;
    if (isWritten && !acts.map((act) => this.m.clash(act, this.place(to), wrote)).includes(true)) return;
    const { t } = this.e;
    const tt = this.theirs.side.tokens(this.theirs.part);
    const [el, el2] = [to.piece.src.token, d.b.piece.src.token];
    const carried = (xml: string): string => this.m.carrier.markup(this.#renamed(xml), this.theirs.part, this.now.part);
    const had = childNamed(t, el, "txBody");
    const body2 = childNamed(tt, el2, "txBody");
    this.swap(had, body2, carried, (xml) => this.e.after(childNamed(t, el, "style") ?? lookOf(this.e, el) ?? el, xml));
  }

  /** `restyled`: what its words take from round them comes from theirs now, so what they state themselves does too. */
  mergeInside(d: PieceDiff, own: PieceDiff | null, to: PieceAt, format: Act | null, restyled: boolean): void {
    const at = (sheet: Sheet, p: PieceAt): BodyAt | null => (p.piece.text === null ? null : { side: sheet.side, part: sheet.part, slide: sheet.slide, at: { piece: p.path }, body: p.piece.text });
    if (d.body !== null && (d.a.piece.text === null || d.b.piece.text === null)) this.#mergeAlone(d, d.body, own, to);
    else if (d.body !== null) {
      const [b, t, n] = [at(this.base, d.a), at(this.theirs, d.b), at(this.now, to)];
      if (b !== null && t !== null && n !== null) {
        const acts = ownActs(this.m, d.body);
        const whole = { ...d.body, pairs: d.body.pairs.map((k) => ({ ...k, looks: looksOf(this.m.rule, rowOf(b, [k.a]), rowOf(t, [k.b]), k.regions, true) })) };
        const all: BodyActs = { ...acts, pair: (k, part) => (part === "format" ? format : this.m.act(d.body?.pairs.find((x) => x.a === k.a) ?? k, part)) };
        const order = mergeBody(this.m, restyled ? whole : d.body, own?.body ?? null, b, t, n, restyled ? all : acts, (k) => ({ slide: this.slide, unit: "paragraph", path: to.path, at: k }));
        if ([...order].some(([x, y]) => x !== y)) this.paragraphs.set(to.piece.fileId, order);
      }
    }
    if (d.table !== null) mergeTable(this.m, d.table, own?.table ?? null, format, [this.base, d.a], [this.theirs, d.b], [this.now, to], this.slide, own?.table?.props ?? []);
  }
}

/** A piece's element, or the mc:AlternateContent round it, which is the piece. */
export function outer(t: PartEdit["t"], el: number): number {
  let at = el;
  for (let p = t.parent[el] ?? -1; p > 0; p = t.parent[p] ?? -1) {
    if (isEl(t, p, "AlternateContent", MC)) at = p;
    else if (!["Choice", "Fallback"].some((n) => isEl(t, p, n, MC))) break;
  }
  return at;
}

/** A comment that one side put in, by the shapes of its slide it is on: the shape itself first. */
interface Remark {
  readonly on: readonly number[];
  readonly text: string;
}

export function mergeSheet(
  m: Merge,
  t: SheetDiff,
  n: SheetDiff | null,
  base: Sheet,
  theirs: Sheet,
  now: Sheet,
  slide: number | null,
  key: SlideKey | null,
  remarks: readonly (Remark & { readonly act: Act })[] = [],
  own: readonly Remark[] = [],
): SheetMerged {
  const s = new SheetMerge(m, t, n, base, theirs, now, slide, key);
  s.keepFor(remarks, own);
  s.run();
  return { charts: s.charts, diagrams: s.diagrams, toNow: s.ids, gone: s.gone, came: s.came, paragraphs: s.paragraphs };
}

