// Pieces that stand on others on purpose, or beside words whose box alone they meet: the pictures and groups of a wheel
// drawn about one middle, a "*" set on a card's corner, an arrow that passes the end of a word in a wider text box, and
// a stamp, "Voted down", set askew on a card.
import { joinedOn, stoodOf, type Point } from "@agentic-office/service/core/connect";
import type { Box } from "@agentic-office/types";
import { pairOf } from "../deck/overlaps.ts";
import type { Placed } from "../deck/drawn.ts";
import type { StillFault } from "../still-faults.ts";
import { middle, pointsOf, within } from "./deck-words-crossed.ts";
import type { Slide } from "./drawn-slide.ts";

const ROUND = new Set(["ellipse", "pie", "blockArc", "arc", "donut", "chord", "flowChartOr", "flowChartConnector", "flowChartSummingJunction"]);
/** How many round shapes about one middle are a wheel, and how far apart their middles are at the most, 0.05 in. */
const [RINGS, SAME] = [3, 45_720];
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

function onPurpose(s: Slide, f: StillFault, two: readonly Placed[]): boolean {
  const isClear = f.seen.startsWith("it runs over ");
  if (two.some(isSign)) return isClear;
  const [, front] = two;
  if (isClear && front !== undefined && isStamp(front)) return true;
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
export function isSetOn(s: Slide, f: StillFault): boolean {
  const through = throughOf(f);
  if (through.length > 0) return through.every((a) => passes(s, placed(s, ownOf(f)), placed(s, a)));
  const of = (pairOf(f.key)?.of ?? "").split(" ").map((a) => placed(s, a));
  // The one behind first.
  const two = s.fit.all.filter((p) => of.includes(p));
  return two.length === 2 && onPurpose(s, f, two);
}
