// A group grows round its members, as PowerPoint grows one round a member a person drags out of it: once the batch's
// pieces and connectors have their new places, each group whose moved member stands past its box takes the box that
// holds both, in its own space and in its parent's, and every member stays where it is on the slide.
import type { Emu } from "@agentic-office/types";
import { groupSpace, put, seenBox, type Point, type Rect } from "../../connect/index.ts";
import type { SlideModel, Xfrm } from "../../pml/index.ts";
import { forward } from "./frame.ts";
import { editOf, placesOf, type Place } from "./places.ts";
import { anchorAt } from "./targets.ts";
import type { LookWork } from "./work.ts";

const emu = (n: number): Emu => Math.round(n) as Emu;

const isMember = (group: Place, p: Place): boolean =>
  p.path.length === group.path.length + 1 && group.path.every((v, i) => p.path[i] === v);

/** The group's transform once its own space holds `r` too, or null where it does. */
function grown(x: Xfrm, r: Rect): Xfrm | null {
  const c = x.child;
  if (c === null || c.cx <= 0 || c.cy <= 0) return null;
  const [l, t] = [Math.min(c.x, Math.floor(r.l)), Math.min(c.y, Math.floor(r.t))];
  const [right, foot] = [Math.max(c.x + c.cx, Math.ceil(r.r)), Math.max(c.y + c.cy, Math.ceil(r.b))];
  if (l === c.x && t === c.y && right === c.x + c.cx && foot === c.y + c.cy) return null;
  const child = { x: emu(l), y: emu(t), cx: emu(right - l), cy: emu(foot - t) };
  // Its middle goes where its own turn and flips take the middle of the larger space.
  const [mx, my]: Point = put(groupSpace([x]), [(l + right) / 2, (t + foot) / 2]);
  const [cx, cy] = [(child.cx * x.cx) / c.cx, (child.cy * x.cy) / c.cy];
  return { ...x, x: emu(mx - cx / 2), y: emu(my - cy / 2), cx: emu(cx), cy: emu(cy), child };
}

const own = ({ x, y, cx, cy, rot }: Xfrm) => ({ x, y, cx, cy, rot });

function growOne(w: LookWork, slide: SlideModel, path: readonly number[]): void {
  const all = placesOf(w, slide);
  const group = all.find((p) => p.path.join() === path.join());
  if (group === undefined) return;
  const out = all
    .filter((p) => isMember(group, p) && editOf(w, slide, p.piece)?.xfrm !== undefined)
    .map((p) => seenBox(p.now.xfrm, []));
  const to = out.reduce((x, r) => grown(x, r) ?? x, group.now.xfrm);
  const anchor = anchorAt(w, slide, path);
  if (to === group.now.xfrm || anchor === null) return;
  const op = w.facts.pieces.findLast((f) => all.some((p) => isMember(group, p) && anchorAt(w, slide, p.path) === f.anchor))?.op;
  if (op === undefined) return;
  w.piece(slide, group.piece).xfrm = { x: to.x, y: to.y, cx: to.cx, cy: to.cy, child: to.child };
  const box = forward({ own: own(to), groups: group.now.groups });
  w.d.declare({ op, anchor, kind: path.length > 1 ? "member" : "piece", text: null, box });
  w.facts.pieces.push({ op, anchor, before: group.piece.box, after: box, what: "grown round its members" });
  w.changed(slide, anchor);
  for (const p of placesOf(w, slide)) {
    const at = p.path.length > path.length && path.every((v, i) => p.path[i] === v) ? anchorAt(w, slide, p.path) : null;
    if (at === null) continue;
    w.d.declare({ op, anchor: at, kind: "member", text: null, box: forward({ own: own(p.now.xfrm), groups: p.now.groups }) });
  }
}

/** Grows every group a member of the batch's was moved out of, the innermost first. */
export function growGroups(w: LookWork): void {
  const slides = new Set([...w.pieces.values()].filter((e) => e.xfrm !== undefined).map((e) => e.slide));
  for (const slide of slides) {
    const groups = placesOf(w, slide).filter((p) => p.piece.children.length > 0).map((p) => p.path);
    for (const path of groups.toSorted((a, b) => b.length - a.length)) growOne(w, slide, path);
  }
}
