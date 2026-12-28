// Pieces that stand on others on purpose, or beside words whose box alone they meet: the pictures and groups of a wheel
// drawn about one middle, a "*" set on a card's corner, an arrow that passes the end of a word in a wider text box, and
// a stamp, "Voted down", set askew on a card.
import { joinedOn, stoodOf, type Point } from "@agentic-office/service/core/connect";
import type { Box } from "@agentic-office/types";
import { bodyWords } from "@agentic-office/service/ao/check";
import { pairOf } from "../overlaps.ts";
import type { DrawnDeck, Placed } from "../drawn.ts";
import type { StillFault } from "@agentic-office/service/ao/found";
import { middle, pointsOf, within } from "./deck-words-crossed.ts";
import type { Slide } from "./drawn-slide.ts";

const ROUND = new Set(["ellipse", "pie", "blockArc", "arc", "donut", "chord", "flowChartOr", "flowChartConnector", "flowChartSummingJunction"]);
/** How many round shapes about one middle are a wheel, and how far apart their middles are at the most, 0.05 in. */
const [RINGS, SAME] = [3, 45_720];
/** How far the middle of a badge may stand from the edge that it is set on, 0.02 in. */
const HAIR = 18_288;
/** Words no longer than this, 0.2 in, are met wherever a line is over them. */
const SHORT = 182_880;

const centre = ({ x, y, w, h }: Box): Point => [x + w / 2, y + h / 2];
const apart = ([x, y]: Point, [p, q]: Point): number => Math.hypot(x - p, y - q);

/** The middle and the reach of the wheel that a slide draws; null where it draws none. */
function wheelOn(s: Slide): { readonly at: Point; readonly reach: number } | null {
  const rings = s.fit.all.flatMap(([p]) => (!p.hidden && ROUND.has(p.geometry ?? "") ? [p.box] : []));
  const [ring] = rings.flatMap((r) => { const same = rings.filter((x) => apart(centre(x), centre(r)) <= SAME); return same.length < RINGS ? [] : [same]; });
  const [first] = ring ?? [];
  return ring === undefined || first === undefined ? null : { at: centre(first), reach: Math.max(...ring.map((b) => Math.max(b.w, b.h) / 2)) };
}

const placed = (s: Slide, anchor: string): Placed | undefined => s.fit.all.find(([, at]) => at === s.at.get(anchor));
const wordsOf = ([p]: Placed): string => (p.text?.paragraphs ?? []).flatMap((x) => x.runs.map((r) => ("text" in r ? r.text : ""))).join("").trim();
/** A mark such as "*" or "†", which is set on the corner of what it marks. */
const isSign = (p: Placed): boolean => /^[^\p{L}\p{N}\s]{1,2}$/u.test(wordsOf(p));

/** A filled shape with words that is turned a little, or a star: nobody sets one so by mistake. */
const isStamp = (p: Placed): boolean => p[0].kind === "shape" && p[2]?.opaque === true && wordsOf(p) !== "" && (p[2].turned || /^(?:star|irregularSeal)/u.test(p[0].geometry ?? ""));

/** How far off an edge or a corner the middle of a small badge may be, as a share of its side: a card set over another by mistake is no badge of it. */
const OFF = 0.3;
/** A small badge is no wider and no higher than this share of its card. */
const SMALL = 0.4;
/**
 * Whether a filled shape with words stands on the top or the foot of a larger one, half over it to a hair, as a badge does;
 * `loosely`: or a small one about on any edge or corner of it.
 */
function isBadge([p, , e]: Placed, [on, , under]: Placed, loosely: boolean): boolean {
  if (p.kind !== "shape" || on.kind !== "shape" || e?.opaque !== true || under === undefined || bodyWords(p.text) === "") return false;
  const [a, b] = [e.box, under.box];
  const [x, y] = centre(a);
  if ([b.y, b.y + b.h].some((edge) => Math.abs(y - edge) <= HAIR) && a.x >= b.x && a.x + a.w <= b.x + b.w && 2 * a.h <= b.h) return true;
  if (!loosely) return false;
  const [ox, oy] = [OFF * a.w, OFF * a.h];
  const isOnEdge = [b.x, b.x + b.w].some((edge) => Math.abs(x - edge) <= ox) || [b.y, b.y + b.h].some((edge) => Math.abs(y - edge) <= oy);
  return a.w <= SMALL * b.w && a.h <= SMALL * b.h && isOnEdge && x >= b.x - ox && x <= b.x + b.w + ox && y >= b.y - oy && y <= b.y + b.h + oy;
}

const isIn = (a: Box, b: Box): boolean => a.x >= b.x && a.y >= b.y && a.x + a.w <= b.x + b.w && a.y + a.h <= b.y + b.h;
const meets = (from: number, by: number, x: number, w: number): boolean => Math.min(from + by, x + w) - Math.max(from, x) > HAIR;

/** Whether a filled shape lies on empty cells of one row of a table, as a bar of a calendar does; not known where its rows grew. */
function isBar([p, , e]: Placed, [on, , under]: Placed): boolean {
  if (p.kind !== "shape" || e?.opaque !== true || under === undefined || on.table === null || !isIn(e.box, under.box)) return false;
  const { cols, rows } = on.table;
  const [a, b] = [e.box, under.box];
  const startOf = (sizes: readonly number[], k: number): number => sizes.slice(0, k).reduce((n, x) => n + x, 0);
  const highs = rows.map((r) => r.h);
  const [row, ...more] = rows.filter((r, i) => meets(b.y + startOf(highs, i), r.h, a.y, a.h));
  if (row === undefined || more.length > 0 || b.h > startOf(highs, rows.length) + SAME) return false;
  return row.cells.every((c, k) => !meets(b.x + startOf(cols, k), cols[k] ?? 0, a.x, a.w) || (bodyWords(c.text) === "" && !c.hMerge && !c.vMerge));
}

/** Whether a picture is set into another, whole and at most half as wide and as high, or both are turned a little as prints on a table lie. */
function isInset([p, , e]: Placed, [on, , under]: Placed): boolean {
  if (p.kind !== "picture" || on.kind !== "picture" || e === undefined || under === undefined) return false;
  return (e.turned && under.turned) || (isIn(e.box, under.box) && 2 * e.box.w <= under.box.w && 2 * e.box.h <= under.box.h);
}

/** Whether words lie turned behind all else on every slide, as "DRAFT" does. */
function isWatermark({ deck: { slides } }: DrawnDeck, [p, path, e]: Placed): boolean {
  const words = bodyWords(p.text);
  return e?.turned === true && !e.opaque && path.join() === "0" && words !== "" && slides.length > 1 && slides.every(({ pieces: [first] }) => first?.rotation === p.rotation && bodyWords(first.text) === words);
}

/**
 * Whether two pieces that stand on one another, the one behind first, do so on purpose. `isClear`: the front one hides none
 * of the other's words; `loosely`: a small badge on any edge or corner is meant too.
 */
export function onPurpose(d: DrawnDeck, s: Slide, isClear: boolean, two: readonly Placed[], loosely = false): boolean {
  if (two.some((p) => isWatermark(d, p))) return true;
  if (two.some(isSign)) return isClear;
  const [back, front] = two;
  if (back !== undefined && front !== undefined && (isBar(front, back) || (isClear && (isStamp(front) || isBadge(front, back, loosely) || isInset(front, back))))) return true;
  if (!two.some(([p]) => p.kind === "group" || p.kind === "picture")) return false;
  const wheel = wheelOn(s);
  return wheel !== null && two.every(([p]) => apart(centre(p.box), wheel.at) <= wheel.reach);
}

/** The pieces an arrow is said to run through, by their anchors: its line in the receipt has them all, its key the first. */
const throughOf = (f: StillFault): string[] => {
  const [, first] = /^\w+>through (\w+)$/u.exec(f.key) ?? [];
  if (first === undefined) return [];
  return (/: it runs through ((?:\{\w+\}(?:, | and )?)+):/u.exec(f.line ?? "")?.[1]?.match(/\w{6}/gu) ?? [first]);
};
/** The middle of the letters of a line of words, and all of one as short as "3". */
const core = (w: Box): Box => (w.w > SHORT ? middle(w) : { ...middle(w), x: w.x, w: w.w });
/** Whether an arrow meets the box of a text that has neither ground nor outline, and the middle of none of its words. */
function passes(s: Slide, own: Placed | undefined, on: Placed | undefined): boolean {
  const [text, , extent] = on ?? [];
  if (own === undefined || text === undefined || extent === undefined || text.kind !== "text" || extent.opaque || extent.turned || text.outline || extent.words.length === 0) return false;
  const points = pointsOf(joinedOn(stoodOf(s.fit.slide.pieces)).find((l) => l.c.piece === own[0])?.path ?? []);
  return points.length > 0 && !points.some((x) => extent.words.some((w) => within(core(w), x)));
}

const ownOf = (f: StillFault): string => f.key.split(">")[0] ?? "";
/** Whether a fault is of two pieces that stand so on purpose, or of an arrow that runs through no word. */
export function isSetOn(d: DrawnDeck, s: Slide, f: StillFault): boolean {
  const through = throughOf(f);
  if (through.length > 0) return through.every((a) => passes(s, placed(s, ownOf(f)), placed(s, a)));
  const of = (pairOf(f.key)?.of ?? "").split(" ").map((a) => placed(s, a));
  // The one behind first.
  const two = s.fit.all.filter((p) => of.includes(p));
  return two.length === 2 && onPurpose(d, s, f.seen.startsWith("it runs over "), two);
}
