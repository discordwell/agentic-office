// The connectors a batch leads along. Once its pieces have their new places, each connector with an end on one that
// moved keeps its glue and is drawn anew between its two sites (core/connect), as PowerPoint draws it when a person
// drags the piece: straight, elbow or curve, in a group and out of one. An end on a piece that stays, or on none,
// stands still; both ends moved alike, the connector moves with them as it is. A label beside its run goes with it. A
// connector the batch moves by itself, off what it is glued to, is refused: it goes where its pieces go.
import type { RefusalReason } from "@agentic-office/contracts";
import type { Emu, OpId } from "@agentic-office/types";
import {
  back,
  coverOf,
  drawnPath,
  groupSpace,
  keptAdjusts,
  kindOf,
  joinedOn,
  labelStep,
  put,
  routed,
  siteOf,
  tieOf,
  wayOf,
  wordsBeside,
  type Affine,
  type End,
  type Glue,
  type Point,
  type Rect,
  type Route,
  type Stood,
} from "../../connect/index.ts";
import type { SlideModel, Xfrm } from "../../pml/index.ts";
import { forward, placedAt } from "./frame.ts";
import { editOf, moved, placesOf, type Place } from "./places.ts";
import { anchorAt } from "./targets.ts";
import type { LookWork } from "./work.ts";

/** An end of a connector: what it is glued to, null for a loose one, and where it stands before and after. */
interface Tied {
  readonly on: Place | null;
  readonly glue: Glue | null;
  readonly was: End;
  readonly now: End;
}

/** An end in the space `into` takes the slide to; `out`: a point further out of the piece. */
const endIn = (into: Affine, at: Point, out: Point, box: Rect | null): End => {
  const [a, b] = [put(into, at), put(into, out)];
  return { at: a, way: wayOf(a, b), box };
};

/** The next point of a path from `first` that is not on it, which a loose end's run goes to. */
const next = (path: readonly Point[]): Point =>
  path.find(([x, y]) => Math.hypot(x - (path[0]?.[0] ?? 0), y - (path[0]?.[1] ?? 0)) > 1) ?? path[0] ?? [0, 0];

function tied(c: Place, all: readonly Place[], which: "start" | "end"): Tied {
  const path = (s: Stood): Point[] => {
    const p = drawnPath(c.piece, s.xfrm, s.groups);
    return which === "start" ? p : p.toReversed();
  };
  const [was, now] = [path(c.was), path(c.now)];
  const [intoWas, intoNow] = [back(groupSpace(c.was.groups)), back(groupSpace(c.now.groups))];
  const drawn = was[0] ?? [0, 0];
  const tie = tieOf(c.was, which, all.map((p) => p.was), drawn);
  const on = all.find((p) => p.was === tie?.on);
  if (tie === null || on === undefined)
    return {
      on: null,
      glue: null,
      was: endIn(intoWas, drawn, next(was), null),
      now: endIn(intoNow, now[0] ?? drawn, next(now), null),
    };
  const { glue } = tie;
  const [a, b] = [siteOf(on.was, glue), siteOf(on.now, glue)];
  return {
    on,
    glue,
    was: endIn(intoWas, a.at, a.out, coverOf(on.was, intoWas)),
    now: endIn(intoNow, b.at, b.out, coverOf(on.now, intoNow)),
  };
}

const minus = ([x1, y1]: Point, [x2, y2]: Point): Point => [x1 - x2, y1 - y2];
/** Two steps no further apart than a rounding, in EMU. */
const alike = (a: Point, b: Point): boolean => Math.hypot(...minus(a, b)) <= 3;

interface Led {
  readonly c: Place;
  readonly xfrm: Xfrm;
  readonly run: Route | null;
  readonly ends: readonly [Tied, Tied];
}

/** Where a connector goes with the pieces it is glued to; null where it stays as it is in its group. */
function led(c: Place, ends: readonly [Tied, Tied]): Led | null {
  const [from, to] = ends;
  const steps = [minus(from.now.at, from.was.at), minus(to.now.at, to.was.at)] as const;
  const { xfrm } = c.was;
  if (alike(...steps)) {
    if (alike(steps[0], [0, 0])) return moved(c) ? { c, xfrm, run: null, ends } : null;
    const [x, y] = [Math.round(xfrm.x + steps[0][0]) as Emu, Math.round(xfrm.y + steps[0][1]) as Emu];
    return { c, xfrm: { ...xfrm, x, y }, run: null, ends };
  }
  const { geometry, adjusts = {} } = c.piece;
  const route = (a: End, b: End): Route => routed(kindOf(geometry), a, b, geometry ?? "line");
  const now = route(from.now, to.now);
  const drawn = { preset: geometry, rot: xfrm.rot, cx: xfrm.cx, cy: xfrm.cy, adjusts };
  const run = { ...now, adjusts: keptAdjusts(drawn, route(from.was, to.was), now) };
  const { x, y, cx, cy, rot, flipH, flipV } = run;
  return { c, xfrm: { x, y, cx, cy, rot, flipH, flipV, child: null }, run, ends };
}

/** The op that moved a piece or a group that holds it. */
function opOf(w: LookWork, slide: SlideModel, ends: readonly Tied[]): OpId {
  const anchors = ends.flatMap(({ on }) =>
    on === null ? [] : on.path.map((_, k) => anchorAt(w, slide, on.path.slice(0, k + 1))),
  );
  return w.facts.pieces.findLast((f) => anchors.includes(f.anchor))?.op ?? w.opId(0);
}

const LED = { arrow: "led by the pieces it joins", label: "led by the connector it names" } as const;

export function declareLed(w: LookWork, slide: SlideModel, p: Place, xfrm: Xfrm, op: OpId, led: keyof typeof LED): void {
  const anchor = anchorAt(w, slide, p.path);
  if (anchor === null) return;
  const { x, y, cx, cy, rot } = xfrm;
  const box = forward({ own: { x, y, cx, cy, rot }, groups: p.now.groups });
  w.d.declare({ op, anchor, kind: p.path.length > 1 ? "member" : "piece", text: null, box });
  const k = w.facts.pieces.findIndex((f) => f.anchor === anchor);
  if (k >= 0) w.facts.pieces.splice(k, 1);
  w.facts.pieces.push({ op, anchor, before: p.piece.box, after: box, what: LED[led], led });
  w.changed(slide, anchor);
}

function writeLed(w: LookWork, slide: SlideModel, l: Led, op: OpId): void {
  const { x, y, cx, cy, rot, flipH, flipV } = l.xfrm;
  const e = w.piece(slide, l.c.piece);
  e.xfrm = { x, y, cx, cy, turn: { rot, flipH, flipV } };
  if (l.run !== null && kindOf(l.run.preset) !== "straight") e.run = l.run;
  // An end drawn at another site than the one it names now names it.
  const named = l.ends.map(({ on, glue }, i) => {
    const had = i === 0 ? l.c.piece.connector?.startSite : l.c.piece.connector?.endSite;
    return on === null || glue?.idx == null || glue.idx === had ? undefined : { id: on.piece.fileId, idx: glue.idx };
  });
  const [start, end] = named;
  if (start !== undefined || end !== undefined)
    e.glue = { ...(start === undefined ? {} : { start }), ...(end === undefined ? {} : { end }) };
  declareLed(w, slide, l.c, l.xfrm, op, "arrow");
}

/** The words that stand by each connector as the slide was. */
export function wordsOf(all: readonly Place[]): Map<Stood, Place[]> {
  const stood = all.map((p) => p.was);
  const out = new Map<Stood, Place[]>();
  for (const [label, { c }] of wordsBeside(stood, joinedOn(stood))) {
    const p = all.find((x) => x.was === label);
    if (p !== undefined) out.set(c, [...(out.get(c) ?? []), p]);
  }
  return out;
}

/** The words beside a connector whose points were `was` moved to stand so beside `now`, but those the batch places. */
export function leadWords(
  w: LookWork,
  slide: SlideModel,
  own: readonly Place[],
  was: readonly Point[],
  now: readonly Point[],
  op: OpId,
): void {
  for (const p of own) {
    if (moved(p)) continue;
    const { box } = p.piece;
    const [dx, dy] = labelStep({ l: box.x, t: box.y, r: box.x + box.w, b: box.y + box.h }, was, now);
    const { x, y, cx, cy, rot } = p.was.xfrm;
    const at = placedAt({ own: { x, y, cx, cy, rot }, groups: p.was.groups }, Math.round(box.x + dx), Math.round(box.y + dy));
    if (at.x === x && at.y === y) continue;
    w.piece(slide, p.piece).xfrm = { x: at.x, y: at.y, cx, cy };
    declareLed(w, slide, p, { ...p.was.xfrm, x: at.x, y: at.y }, op, "label");
  }
}

export const numbered = (adjusts: readonly number[]): Record<string, number> =>
  Object.fromEntries(adjusts.map((v, i) => [`adj${i + 1}`, v]));

function leadOn(w: LookWork, slide: SlideModel): RefusalReason | null {
  const all = placesOf(w, slide);
  if (!all.some(moved)) return null;
  const labelled = wordsOf(all);
  for (const c of all) {
    const { connector, alternate } = c.piece;
    if (connector === null || alternate) continue;
    const ends = [tied(c, all, "start"), tied(c, all, "end")] as const;
    const on = ends.flatMap((e) => (e.on === null ? [] : [e.on]));
    if (on.length === 0) continue;
    const byItself = editOf(w, slide, c.piece)?.xfrm !== undefined;
    if (!on.some(moved) && !moved(c)) continue;
    if (byItself && !on.some(moved)) {
      const anchor = anchorAt(w, slide, c.path);
      if (anchor !== null) return { code: "connected_piece", anchor, connectors: [anchor] };
    }
    const l = led(c, ends);
    if (l === null) continue;
    const op = opOf(w, slide, ends);
    writeLed(w, slide, l, op);
    const like = l.run === null ? c.piece : { geometry: l.run.preset, adjusts: numbered(l.run.adjusts) };
    const was = drawnPath(c.piece, c.was.xfrm, c.was.groups);
    leadWords(w, slide, labelled.get(c.was) ?? [], was, drawnPath(like, l.xfrm, c.now.groups), op);
  }
  return null;
}

/** Leads every connector of the slides the batch moved a piece on; the refusal of one moved by itself. */
export function leadConnectors(w: LookWork): RefusalReason | null {
  const slides = new Set([...w.pieces.values()].filter((e) => e.xfrm !== undefined).map((e) => e.slide));
  for (const s of slides) {
    const why = leadOn(w, s);
    if (why !== null) return why;
  }
  return null;
}
