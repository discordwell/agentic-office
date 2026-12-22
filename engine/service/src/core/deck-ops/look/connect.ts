// connect: a connector drawn between two pieces, glued to both, or one that stands led to others. The sides are the
// ones asked for, else those a person would choose (core/connect/choose.ts); its look is the other connectors'
// (line-look.ts); an end left out stays where it is. A new one is written last on the slide, or in the group that holds
// both its pieces, and its words, "Yes", are a text box beside it (connect-words.ts). It is planned once every piece of
// the batch has its new place. A line between two points of the slide joins nothing: a rule, or an arrow at a word.
import type { RefusalReason } from "@agentic-office/contracts";
import type { AnchorId, ConnectEnd, ConnectOp, Emu, OpId } from "@agentic-office/types";
import {
  back,
  chosen,
  coverOf,
  drawnPath,
  groupSpace,
  inTheWay,
  joinedOn,
  kindOf,
  put,
  routed,
  seenBox,
  shownOn,
  sideOf,
  sitesOf,
  wayOf,
  wordsBeside,
  type Affine,
  type Chosen,
  type End,
  type Joined,
  type Point,
  type Route,
  type Site,
  type Stood,
  type Wish,
} from "../../connect/index.ts";
import { prefixFor } from "../../deck-refs/run-rels.ts";
import { wrongUnit } from "../../deck-write/target.ts";
import { unitAt } from "../../deck-write/units.ts";
import type { PieceModel, SlideModel, Xfrm } from "../../pml/index.ts";
import { A, P } from "../../pml/xml.ts";
import { writeWords } from "./connect-words.ts";
import { forward } from "./frame.ts";
import { declareLed, leadWords, numbered, wordsOf } from "./lead.ts";
import { newLine, type LineSet } from "./line-look.ts";
import { placesOf, type Place } from "./places.ts";
import { invalid, resolveColour } from "./resolve.ts";
import { anchorAt } from "./targets.ts";
import type { LookWork } from "./work.ts";
import { runXml } from "./write-pieces.ts";

/** An op being planned: its slide as the batch leaves it, and where a problem with it is named. */
interface Plan {
  readonly w: LookWork;
  readonly op: ConnectOp;
  readonly id: OpId;
  readonly index: number;
  readonly path: string;
  readonly slide: SlideModel;
  readonly all: readonly Place[];
  /** The slide's other connectors, each as it now stands. */
  readonly others: readonly Joined[];
}

const isRefusal = (x: object): x is RefusalReason => "code" in x;

/** The member of a group that fills it, which an arrow to the group joins: a card's own box. */
function fills(all: readonly Place[], group: Place): Place | null {
  const g = seenBox(group.now.xfrm, group.now.groups);
  const size = (p: Place): number => {
    const b = seenBox(p.now.xfrm, p.now.groups);
    return ((b.r - b.l) * (b.b - b.t)) / Math.max(1, (g.r - g.l) * (g.b - g.t));
  };
  const [most] = all
    .filter((p) => p.path.length > group.path.length && group.path.every((v, i) => p.path[i] === v))
    .filter((p) => sitesOf(p.now).length > 0)
    .sort((a, b) => size(b) - size(a));
  return most !== undefined && size(most) > 0.6 ? most : null;
}

/** The piece an end names, with the side it asks for. */
function wishOf(x: Omit<Plan, "others">, e: ConnectEnd, field: string): (Wish & { readonly place: Place }) | RefusalReason {
  const r = unitAt(x.w.d.bound, e.anchor);
  if (!r.ok) return r.reason;
  const u = r.value;
  if (u.kind !== "piece" && u.kind !== "member") return wrongUnit(u, "a piece a connector joins", null);
  const at = `${x.path}.${field}`;
  if (u.slide !== x.slide)
    return invalid(at, `{${e.anchor}} is on another slide`, "a piece of the slide the connector is on");
  const named = x.all.find((p) => p.piece === u.piece);
  const place = named?.piece.kind === "group" ? fills(x.all, named) : named;
  if (place == null || sitesOf(place.now).length === 0)
    return invalid(
      at,
      `{${e.anchor}} is a ${u.piece.kind === "group" ? "group none of whose members fills it" : u.piece.kind}, which no connector joins`,
      u.piece.kind === "group" ? "one of the group's members" : "a shape, a text box, a picture, a table or a chart",
    );
  return { on: place.now, side: e.side, place };
}

function lineSetOf(x: Pick<Plan, "w" | "op" | "slide" | "path">, back: boolean): LineSet | RefusalReason {
  const { color, widthPt, dash, heads } = x.op;
  const paint =
    color === null
      ? null
      : resolveColour(x.w, {
          ...{ sent: color, field: `${x.path}.color`, slide: x.slide, anchor: null, what: "color" },
          ...{ classRef: null, departure: true, asSaid: true },
          call: () => ({ tool: "deck.shapes", input: {} }),
        });
  if (paint !== null && !paint.ok) return paint.reason;
  return {
    ...(paint === null ? {} : { color: paint.value }),
    ...(widthPt === null ? {} : { width: Math.round(widthPt * 12_700) }),
    ...(dash === null ? {} : { dash: dash === "dot" ? "sysDot" : dash }),
    ...(heads === null ? {} : { heads: back ? { start: heads.to, end: heads.from } : { start: heads.from, end: heads.to } }),
  };
}

/** The deepest group that holds both paths: the parent a connector between them is written in. */
function parentOf(a: Place, b: Place): readonly number[] {
  const up = a.path.slice(0, -1);
  const k = up.findIndex((v, i) => i >= b.path.length - 1 || b.path[i] !== v);
  return k < 0 ? up : up.slice(0, k);
}

const endIn = (into: Affine, on: Stood, s: Site): End => {
  const [at, out] = [put(into, s.at), put(into, s.out)];
  return { at, way: wayOf(at, out), box: coverOf(on, into) };
};

/** The way between two chosen sites, in the space of the group the connector is written in. */
function routeOf(from: Wish, to: Wish, c: Chosen, groups: readonly Xfrm[], line?: string): Route {
  const into = back(groupSpace(groups));
  return routed(c.kind, endIn(into, from.on, c.start), endIn(into, to.on, c.end), line);
}

function choose(x: Plan, from: Wish, to: Wish, run: ConnectOp["run"]): Chosen | RefusalReason {
  const stood = x.all.map((p) => p.now);
  const words = new Set(wordsBeside(stood, x.others).keys());
  const pieces = inTheWay(shownOn(stood), [from.on, to.on]);
  const boxOf = (s: Stood) => seenBox(s.xfrm, s.groups);
  const c = chosen(from, to, run, {
    pieces: pieces.filter((s) => !words.has(s)).map(boxOf),
    words: pieces.filter((s) => words.has(s)).map(boxOf),
    others: x.others,
  });
  return c ?? invalid(x.path, "one of its ends has no side to join", "two pieces with sides");
}

const NAMES = { straight: "Straight Arrow Connector", elbow: "Connector: Elbow", curved: "Connector: Curved" } as const;

/** Where a new connector is written: its parent and the groups that hold it, and the piece it comes after. */
interface Under {
  readonly parent: readonly number[];
  readonly groups: readonly Xfrm[];
  readonly last: PieceModel | null;
  readonly to: { readonly after: AnchorId } | { readonly lastIn: AnchorId };
}

/** Writes a new connector drawn as `r` in its place and with its look; its anchor. */
function added(x: Plan, u: Under, r: Route, name: string, glue: (a: string) => string, isRule: boolean, line: LineSet, joins: string): AnchorId {
  const { w, slide, id } = x;
  const t = w.d.plan.tokens(slide.part);
  const [a, p] = [`${prefixFor(t, A) ?? "a"}:`, `${prefixFor(t, P) ?? "p"}:`];
  const n = w.d.shapeIds.next(slide.part, t);
  const turn = `${r.rot === 0 ? "" : ` rot="${r.rot * 60_000}"`}${r.flipH ? ' flipH="1"' : ""}${r.flipV ? ' flipV="1"' : ""}`;
  const look = newLine(w, slide.part, line, isRule);
  const xml =
    `<${p}cxnSp><${p}nvCxnSpPr><${p}cNvPr id="${n}" name="${name} ${n - 1}"/>${glue(a) === "" ? `<${p}cNvCxnSpPr/>` : `<${p}cNvCxnSpPr>${glue(a)}</${p}cNvCxnSpPr>`}<${p}nvPr/></${p}nvCxnSpPr>` +
    `<${p}spPr><${a}xfrm${turn}><${a}off x="${r.x}" y="${r.y}"/><${a}ext cx="${r.cx}" cy="${r.cy}"/></${a}xfrm>` +
    `${runXml(a, r)}${look.ln}</${p}spPr>${look.style}</${p}cxnSp>`;
  const kind = u.parent.length === 0 ? "piece" : "member";
  const anchor = w.d.mint(id);
  const box = forward({ own: { x: r.x, y: r.y, cx: r.cx, cy: r.cy, rot: r.rot }, groups: u.groups });
  w.added.push({ op: id, slide, after: u.last, xml, anchor, kind, to: u.to });
  w.d.facts.made.push({ op: id, anchor, kind, slide: w.slideNumber(slide), label: "connector", from: null });
  w.d.declare({ op: id, anchor, kind, text: null, box });
  w.facts.pieces.push({ op: id, anchor, before: null, after: box, what: `connector ${joins}` });
  w.changed(slide, anchor);
  return anchor;
}

/** Writes a new connector after the last piece of its parent, and its words beside it. */
function draw(x: Plan, from: Wish & { place: Place }, to: Wish & { place: Place }, c: Chosen, line: LineSet): RefusalReason | null {
  const { w, slide, op } = x;
  const parent = parentOf(from.place, to.place);
  const holder = x.all.find((p) => p.path.length === parent.length && p.path.every((v, i) => parent[i] === v));
  const groups = parent.length === 0 || holder === undefined ? [] : [holder.now.xfrm, ...holder.now.groups];
  const kids = parent.length === 0 || holder === undefined ? slide.pieces : holder.piece.children;
  const last = kids.at(-1);
  const under = last === undefined ? null : anchorAt(w, slide, [...parent, kids.length - 1]);
  if (last === undefined || under === null) return invalid(x.path, "the slide holds no piece", "two pieces to join");
  const r = routeOf(from, to, c, groups);
  const glue = (a: string): string =>
    `<${a}cxnSpLocks/><${a}stCxn id="${from.on.piece.fileId}" idx="${c.start.idx}"/><${a}endCxn id="${to.on.piece.fileId}" idx="${c.end.idx}"/>`;
  const joins = `from {${op.from?.anchor ?? ""}} to {${op.to?.anchor ?? ""}}`;
  const anchor = added(x, { parent, groups, last, to: { after: under } }, r, NAMES[c.kind], glue, false, line, joins);
  if (op.text === null) return null;
  const path = drawnPath({ geometry: r.preset, adjusts: numbered(r.adjusts) }, { ...r, child: null }, groups);
  const after = { piece: last, anchor };
  return writeWords({ ...x, path, from: from.place, to: to.on, text: op.text, field: `${x.path}.text`, after, parent, groups });
}

type Points = NonNullable<ConnectOp["points"]>;
const TURNS = { elbow: "bentConnector3", curved: "curvedConnector3" } as const;

/** A line from one point of the slide to another, in the box PowerPoint draws one in: turned over where it runs back or up. */
function between({ from, to }: Points, run: ConnectOp["run"], headed: boolean): Route {
  return {
    ...{ x: Math.min(from.x, to.x) as Emu, y: Math.min(from.y, to.y) as Emu },
    ...{ cx: Math.abs(to.x - from.x) as Emu, cy: Math.abs(to.y - from.y) as Emu },
    ...{ rot: 0, flipH: to.x < from.x, flipV: to.y < from.y, adjusts: [] },
    preset: run === "elbow" || run === "curved" ? TURNS[run] : headed ? "straightConnector1" : "line",
  };
}

/** A line drawn as near a side's middle as this, in EMU, meets the piece there: a tenth of an inch. */
const MEETS = 91_440;

/** The piece a line's end meets at the middle of a side, as PowerPoint glues one drawn there; null for none. */
function metBy(x: Plan, { x: px, y: py }: Points["from"]): (Wish & { readonly place: Place }) | null {
  const { boxes, behind } = shownOn(x.all.map((p) => p.now));
  const near = x.all
    .filter((p) => boxes.has(p.now) && !behind.has(p.now))
    .flatMap((place) => sitesOf(place.now).map((s) => ({ place, side: sideOf(place.now, s.idx), away: Math.hypot(s.at[0] - px, s.at[1] - py) })))
    .filter((s) => s.side !== null && s.away <= MEETS)
    .sort((a, b) => a.away - b.away)[0];
  return near === undefined ? null : { on: near.place.now, side: near.side, place: near.place };
}

/** Writes a new line by its two points: glued to the two pieces it runs between where both ends meet one, else joined to nothing. */
function drawFree(x: Plan, points: Points, line: LineSet): RefusalReason | null {
  const { slide, op, w } = x;
  const [from, end] = [metBy(x, points.from), metBy(x, points.to)];
  if (from !== null && end !== null && from.place !== end.place) {
    const c = choose(x, from, end, op.run ?? "straight");
    return isRefusal(c) ? c : draw(x, from, end, c, line);
  }
  const headed = op.heads === null || op.heads.from || op.heads.to;
  const last = slide.pieces.at(-1) ?? null;
  const under = last === null ? null : anchorAt(w, slide, [slide.pieces.length - 1]);
  const run = op.run ?? "straight";
  const name = run === "straight" && !headed ? "Straight Connector" : NAMES[run];
  const to = under === null ? { lastIn: op.slide } : { after: under };
  added(x, { parent: [], groups: [], last, to }, between(points, run, headed), name, () => "", !headed, line, "that joins nothing");
  return null;
}

/** A connector that stands, given its new ends, run and line. */
function lead(x: Plan, of: Place, line: LineSet): RefusalReason | null {
  const { w, slide, op, id } = x;
  const own = joinedOn(x.all.map((p) => p.now)).find((j) => j.c === of.now);
  if (own === undefined) return invalid(`${x.path}.of`, "it is no connector", "a connector of the slide");
  const back = of.piece.connector?.heads.start === true && !of.piece.connector.heads.end;
  const [start, end] = back ? [op.to, op.from] : [op.from, op.to];
  const wish = (e: ConnectEnd | null, tie: Joined["start"], field: string): Wish | RefusalReason =>
    e !== null
      ? wishOf(x, e, field)
      : tie === null
        ? invalid(`${x.path}.${field}`, "this end joins no piece", "the piece it is to join")
        : { on: tie.on, side: sideOf(tie.on, tie.glue.idx) };
  const [from, to] = [wish(start, own.start, back ? "to" : "from"), wish(end, own.end, back ? "from" : "to")];
  if (isRefusal(from)) return from;
  if (isRefusal(to)) return to;
  // One asked only another look or words beside it stays as it is drawn, its turns where a hand put them.
  const stays = op.from === null && op.to === null && op.run === null;
  const path = stays ? own.path : redrawn(x, of, from, to, own.path);
  if (isRefusal(path)) return path;
  if (Object.keys(line).length > 0) w.piece(slide, of.piece).line = line;
  if (stays && Object.keys(line).length > 0) declareLed(w, slide, of, of.now.xfrm, id, "arrow");
  if (op.text === null) return null;
  const parent = of.path.slice(0, -1);
  const under = x.all.findLast((p) => p.path.length === of.path.length && `${p.path.slice(0, -1)}` === `${parent}`) ?? of;
  const anchor = anchorAt(w, slide, under.path);
  if (anchor === null) return null;
  const after = { piece: under.piece, anchor };
  const leaves = x.all.find((p) => p.now === from.on) ?? of;
  return writeWords({ ...x, path, from: leaves, to: to.on, text: op.text, field: `${x.path}.text`, after, parent, groups: of.now.groups });
}

/** A connector drawn anew between the sides chosen, with the words that stood beside it; its points. */
function redrawn(x: Plan, of: Place, from: Wish, to: Wish, had: readonly Point[]): readonly Point[] | RefusalReason {
  const { w, slide, op, id } = x;
  // One that ran in line between two sides is drawn as a new one is; an elbow, a curve and a slanted line stay so.
  const was = kindOf(of.piece.geometry);
  const inLine = of.now.xfrm.cx === 0 || of.now.xfrm.cy === 0;
  const c = choose(x, from, to, op.run ?? (was === "straight" && inLine ? null : was));
  if (isRefusal(c)) return c;
  const r = routeOf(from, to, c, of.now.groups, was === "straight" ? (of.piece.geometry ?? undefined) : undefined);
  const { x: left, y: top, cx, cy, rot, flipH, flipV } = r;
  const e = w.piece(slide, of.piece);
  e.xfrm = { x: left, y: top, cx, cy, turn: { rot, flipH, flipV } };
  e.run = r;
  e.glue = {
    start: { id: from.on.piece.fileId, idx: c.start.idx },
    end: { id: to.on.piece.fileId, idx: c.end.idx },
  };
  const now = drawnPath({ geometry: r.preset, adjusts: numbered(r.adjusts) }, { ...r, child: null }, of.now.groups);
  leadWords(w, slide, wordsOf(x.all).get(of.was) ?? [], had, now, id);
  declareLed(w, slide, of, { ...r, child: null }, id, "arrow");
  return now;
}

/** A line that joins nothing and stands, drawn otherwise where it is. */
function restyled(x: Plan, of: Place, line: LineSet): null {
  const { op } = x;
  const e = x.w.piece(x.slide, of.piece);
  if (op.run !== null && op.run !== kindOf(of.piece.geometry))
    e.run = { preset: op.run === "straight" ? "straightConnector1" : TURNS[op.run], adjusts: [] };
  if (Object.keys(line).length > 0) e.line = line;
  declareLed(x.w, x.slide, of, of.now.xfrm, x.id, "arrow");
  return null;
}

/** The same run between other points of the slide. */
function turned(x: Plan, of: Place, points: Points, line: LineSet): RefusalReason | null {
  const { w, slide, op, id } = x;
  const c = of.piece.connector;
  if (c?.start != null || c?.end != null || of.now.groups.length > 0)
    return invalid(`${x.path}.points`, "it joins a piece or is a group's", "a line of the slide that joins nothing");
  const back = c?.heads.start === true && !c.heads.end;
  const was = kindOf(of.piece.geometry);
  const headed = op.heads === null ? c?.heads.start === true || c?.heads.end === true : op.heads.from || op.heads.to;
  const r = between(back ? { from: points.to, to: points.from } : points, op.run ?? was, headed);
  const e = w.piece(slide, of.piece);
  e.xfrm = { x: r.x, y: r.y, cx: r.cx, cy: r.cy, turn: { rot: r.rot, flipH: r.flipH, flipV: r.flipV } };
  if (kindOf(r.preset) !== was) e.run = r;
  if (Object.keys(line).length > 0) e.line = line;
  declareLed(w, slide, of, { ...r, child: null }, id, "arrow");
  return null;
}

export function planConnect(w: LookWork, op: ConnectOp, index: number, id: OpId): RefusalReason | null {
  const path = `ops[${index}].connector`;
  const s = unitAt(w.d.bound, op.slide);
  if (!s.ok) return s.reason;
  if (s.value.kind !== "slide") return wrongUnit(s.value, "the slide the connector is on", null);
  const { slide } = s.value;
  const all = placesOf(w, slide);
  const of = op.connector === null ? null : standing(w, op.connector.anchor, all, path);
  if (of !== null && isRefusal(of)) return of;
  const others = joinedOn(all.map((p) => p.now)).filter((j) => j.c !== of?.now);
  const x: Plan = { w, op, id, index, path, slide, all, others };
  const heads = of?.piece.connector?.heads;
  const line = lineSetOf(x, heads?.start === true && !heads.end);
  if (isRefusal(line)) return line;
  if (of !== null && op.points !== undefined) return turned(x, of, op.points, line);
  if (of !== null) {
    const loose = of.piece.connector?.start == null && of.piece.connector?.end == null && op.from === null && op.to === null;
    return loose ? restyled(x, of, line) : lead(x, of, line);
  }
  if (op.points !== undefined) return drawFree(x, op.points, line);
  if (op.from === null || op.to === null) return invalid(path, "a new connector with one end", "the two pieces it joins");
  const [from, to] = [wishOf(x, op.from, "from"), wishOf(x, op.to, "to")];
  if (isRefusal(from)) return from;
  if (isRefusal(to)) return to;
  const c = choose(x, from, to, op.run);
  return isRefusal(c) ? c : draw(x, from, to, c, line);
}

/** The connector an op leads elsewhere, where it stands. */
function standing(w: LookWork, anchor: AnchorId, all: readonly Place[], path: string): Place | RefusalReason {
  const r = unitAt(w.d.bound, anchor);
  if (!r.ok) return r.reason;
  const u = r.value;
  const place = u.kind === "piece" || u.kind === "member" ? all.find((p) => p.piece === u.piece) : undefined;
  return place?.piece.connector == null || place.piece.alternate
    ? invalid(`${path}.of`, `{${anchor}} is no connector`, "a connector of the slide")
    : place;
}

