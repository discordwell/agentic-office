// The stamps a page's content prints: each pagination section (walk.ts) that draws one line of text and nothing else,
// placed on the page as it is shown. Where it sits, a corner, an edge's middle or the centre, is read from where it
// lies, so a stamp another tool wrote reads as one ao wrote.
import type { ObjRef, Rect, StampAt } from "@agentic-office/types";
import type { ObjectDoc } from "../objects/index.ts";
import type { PageStamp } from "../read/model.ts";
import { displaySize, toDisplayPoint, type PageNode } from "../read/pages.ts";
import { sectionsOf, type Run, type Section } from "./walk.ts";

/** Runs whose baselines lie within this share of the size of each other are on one line. */
const LEVEL = 0.3;
/** A gap between two runs wider than this share of the size is a space between words. */
const SPACE = 0.25;
/** A stamp whose sides lie within this share of the page apart from its two edges is centred between them. */
const CENTRED = 0.1;

type Row = "top" | "middle" | "bottom";
type Col = "left" | "centre" | "right";

/** A place's row and column on the page. */
export function partsOf(at: StampAt): { readonly row: Row; readonly col: Col } {
  if (at === "centre") return { row: "middle", col: "centre" };
  const [row, col] = at.split(" ") as [Row, Col];
  return { row, col };
}

const named = (row: Row, col: Col): StampAt =>
  row === "middle" && col === "centre" ? "centre" : (`${row} ${col}` as StampAt);

/** Which side a box keeps to, from its distances to the near and far edges of a span `of` long. */
function sideOf<T>(near: number, far: number, of: number, sides: readonly [T, T, T]): T {
  if (Math.abs(near - far) <= CENTRED * of) return sides[1];
  return near < far ? sides[0] : sides[2];
}

/** Where a box lies on a page of display size `w` by `h`. */
function stampAt(rect: Rect, w: number, h: number): StampAt {
  const col = sideOf(rect.x0, w - rect.x1, w, ["left", "centre", "right"] as const);
  const row = sideOf(rect.top, h - rect.bottom, h, ["top", "middle", "bottom"] as const);
  return named(row, col);
}

interface Shown {
  readonly x0: number;
  readonly x1: number;
  readonly base: number;
  readonly run: Run;
}

/** A run as the page shows it, left to right along a level baseline; null when it runs any other way. */
function shownOf(page: PageNode, run: Run): Shown | null {
  const a = toDisplayPoint(page, run.from.x, run.from.y);
  const b = toDisplayPoint(page, run.to.x, run.to.y);
  if (b.x < a.x - 0.01 || Math.abs(b.y - a.y) > 0.5) return null;
  return { x0: a.x, x1: b.x, base: a.y, run };
}

/** A section's one line of text, its box and its size; null when it is not one line of text alone. */
function lineOf(
  page: PageNode,
  s: Section,
): { readonly text: string; readonly rect: Rect; readonly size: number } | null {
  if (s.painted || s.runs.length === 0) return null;
  const runs = s.runs.map((r) => shownOf(page, r));
  if (runs.some((r) => r === null)) return null;
  const shown = (runs as Shown[]).sort((a, b) => a.x0 - b.x0);
  const size = Math.max(...shown.map((r) => r.run.size));
  const base = shown[0]?.base ?? 0;
  if (shown.some((r) => Math.abs(r.base - base) > LEVEL * size)) return null;
  let text = "";
  let end = -Infinity;
  for (const r of shown) {
    const gap = text !== "" && r.x0 - end > SPACE * size;
    if (gap && !text.endsWith(" ") && !r.run.text.startsWith(" ")) text += " ";
    text += r.run.text;
    end = Math.max(end, r.x1);
  }
  const line = text.replace(/\s+/gu, " ").trim();
  if (line === "") return null;
  const rect = {
    x0: Math.min(...shown.map((r) => r.x0)),
    top: base - Math.max(...shown.map((r) => r.run.ascent * r.run.size)),
    x1: end,
    bottom: base - Math.min(...shown.map((r) => r.run.descent * r.run.size)),
  };
  return { text: line, rect, size: Math.round(size * 10) / 10 };
}

/** The stamps of a page whose content streams are `streams`, in content order. */
export function stampsOf(doc: ObjectDoc, page: PageNode, streams: readonly ObjRef[]): PageStamp[] {
  const { w, h } = displaySize(page);
  return sectionsOf(doc, streams, page.resources).flatMap((s) => {
    const line = lineOf(page, s);
    if (line === null || s.end === null) return [];
    const stream = streams[s.start.stream];
    const whole = s.end.stream === s.start.stream && stream !== undefined;
    return [
      {
        at: stampAt(line.rect, w, h),
        ...line,
        in: whole ? { stream, from: s.start.at, to: s.end.at } : null,
      },
    ];
  });
}
