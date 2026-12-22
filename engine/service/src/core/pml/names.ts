// Placeholder names: a placeholder is named by its role in a person's words. When two of a layout share a word, each
// takes its side by position; a short body above a content placeholder is a heading, as in "Comparison", and one below
// it is its takeaway, as in the starter's "Content and Takeaway"; a short body directly above a title is its kicker, as
// on the starter's "Title Slide", and one directly under a picture its caption. One whose prompt is a figure, as "01" or
// "00%", takes a number. Names that still collide are numbered in idx order. The rule reads the layout alone, so a name
// is stable across a turn. obj and body give one name, because a LibreOffice save retypes obj as body.
import type { PhType, PlaceholderName } from "@agentic-office/contracts";
import type { Box } from "@agentic-office/types";

const WORDS: Readonly<Record<PhType, string>> = {
  title: "title",
  ctrTitle: "title",
  subTitle: "subtitle",
  body: "content",
  obj: "content",
  pic: "picture",
  chart: "chart",
  tbl: "table",
  clipArt: "clip art",
  dgm: "diagram",
  media: "media",
  dt: "date",
  ftr: "footer",
  sldNum: "slide number",
  hdr: "header",
  sldImg: "slide image",
};

export interface Placed {
  readonly type: PhType;
  readonly idx: number;
  /** The layout's box, else its master's; null when neither gives one. */
  readonly box: Box | null;
  /** The words it prompts with, where it has any. */
  readonly prompt?: string;
}

const midX = (b: Box): number => b.x + b.w / 2;
const midY = (b: Box): number => b.y + b.h / 2;
/** 0.1 in, in EMU: how far a heading's bottom may sit below its content's top, or a takeaway's top above its bottom. */
const SLACK = 91_440;
/** 1.2 in: the tallest a kicker stands, a divider's large number among them. */
const KICKER = 1_097_280;

const across = (a: Box, b: Box): boolean =>
  Math.min(a.x + a.w, b.x + b.w) - Math.max(a.x, b.x) > Math.min(a.w, b.w) / 2;

/** A prompt that shows a figure goes there: "1", "01", "00%", "#", "$XX". */
const FIGURE = /^[^\p{L}\p{N}#]{0,2}(?:[\d#]{1,3}|[xX]{2,3})[^\p{L}\p{N}]{0,2}$/u;

/**
 * A short body placeholder directly above a content placeholder, overlapping it across, is its heading; one directly
 * below it is its takeaway; a short body directly above a title is its kicker, and one right under a picture its caption.
 */
function roleOf(p: Placed, all: readonly Placed[]): "number" | "heading" | "takeaway" | "kicker" | "caption" | null {
  const a = p.box;
  if (WORDS[p.type] !== "content") return null;
  if (FIGURE.test(p.prompt ?? "")) return "number";
  if (a === null) return null;
  for (const q of all) {
    const b = q.box;
    if (q === p || b === null || !across(a, b)) continue;
    if (WORDS[q.type] === "title" && p.type === "body" && a.h < KICKER && a.y + a.h <= b.y + SLACK) return "kicker";
    if (a.h >= b.h / 2) continue;
    if (q.type === "pic" && p.type === "body" && Math.abs(a.y - b.y - b.h) <= 2 * SLACK) return "caption";
    if (WORDS[q.type] !== "content") continue;
    if (a.y + a.h <= b.y + SLACK) return "heading";
    if (a.y >= b.y + b.h - SLACK) return "takeaway";
  }
  return null;
}

/** Two placeholders by side: left and right when they sit side by side, else top and bottom. */
function sides(pair: readonly [Placed, Placed]): [string, string] | null {
  const [a, b] = [pair[0].box, pair[1].box];
  if (a === null || b === null) return null;
  const across = Math.abs(midX(a) - midX(b)) >= Math.abs(midY(a) - midY(b));
  if (across) return midX(a) <= midX(b) ? ["left", "right"] : ["right", "left"];
  return midY(a) <= midY(b) ? ["top", "bottom"] : ["bottom", "top"];
}

/** The name of each placeholder of one layout or master, in the order given. */
export function placeholderNames(placed: readonly Placed[]): PlaceholderName[] {
  const roles = new Map(placed.map((p) => [p, roleOf(p, placed)] as const));
  const headings = [...roles.values()].filter((r) => r === "heading").length;
  const word = (p: Placed): string => roles.get(p) ?? WORDS[p.type];
  const names = new Map<Placed, string>();
  const groups = new Map<string, Placed[]>();
  for (const p of placed) groups.set(word(p), [...(groups.get(word(p)) ?? []), p]);
  for (const [w, group] of groups) {
    const side = group.length === 2 ? sides([group[0] as Placed, group[1] as Placed]) : null;
    if (group.length === 1) names.set(group[0] as Placed, w);
    else if (side !== null) {
      const bare = w === "content" && headings === 0;
      group.forEach((p, k) => names.set(p, bare ? (side[k] ?? "") : `${side[k] ?? ""} ${w}`));
    } else
      [...group].sort((a, b) => a.idx - b.idx).forEach((p, k) => names.set(p, `${w} ${k + 1}`));
  }
  return numberCollisions(placed, names);
}

function numberCollisions(
  placed: readonly Placed[],
  names: ReadonlyMap<Placed, string>,
): PlaceholderName[] {
  const count = new Map<string, number>();
  for (const n of names.values()) count.set(n, (count.get(n) ?? 0) + 1);
  const seen = new Map<string, number>();
  const byIdx = [...placed].sort((a, b) => a.idx - b.idx);
  const final = new Map<Placed, string>();
  for (const p of byIdx) {
    const n = names.get(p) ?? WORDS[p.type];
    if ((count.get(n) ?? 0) < 2) final.set(p, n);
    else {
      const k = (seen.get(n) ?? 0) + 1;
      seen.set(n, k);
      final.set(p, `${n} ${k}`);
    }
  }
  return placed.map((p) => (final.get(p) ?? "") as PlaceholderName);
}
