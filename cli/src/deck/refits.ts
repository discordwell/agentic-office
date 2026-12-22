// Frames a save refit with no line asking: a table whose header row was marked, a box that grows with its words, a
// placeholder a layout change moved, a group's member a row add scaled. Each piece on a slide the save wrote whose
// box the file read back holds otherwise than the base did, less those a written line placed, is named with both boxes.
import {
  allPieces,
  parseSlide,
  type InchBox,
  type PieceNode,
} from "@agentic-office/service/ao/deck";
import { isHeight, sameBox, sameInch, type Change } from "./change.ts";
import { knownOf, type DeckBase, type Layout } from "./folder.ts";

export const boxText = (b: InchBox): string =>
  `x ${b.x.toFixed(2)} y ${b.y.toFixed(2)} w ${b.w.toFixed(2)} h ${b.h.toFixed(2)}`;

/** The anchors a written change placed, members of a placed group included, and the slides it laid out anew. */
function placedBy(written: readonly Change[], pieces: ReadonlyMap<string, PieceNode>): Set<string> {
  const out = new Set<string>();
  for (const c of written) {
    const relayout = c.tool === "deck.slides" && "layout" in c.op;
    const places = c.tool === "deck.place" || isHeight(c) || (c.tool === "deck.style" && "match" in c.op);
    if (!places && !relayout) continue;
    // A row add places the row's pieces; what else in their group it scales to keep the span, it names here. A copy
    // at its own box places nothing else.
    const row = "row" in c.op || "copy" in c.op;
    for (const a of c.anchors) {
      out.add(a);
      if (row) continue;
      const p = pieces.get(a);
      if (p !== undefined) for (const m of allPieces([p])) out.add(m.anchor ?? "");
    }
  }
  return out;
}

/** A slide file's pieces, members included, by anchor. */
export const byAnchor = (text: string, base: DeckBase): Map<string, PieceNode> =>
  new Map(
    allPieces(parseSlide(text, knownOf(base), base.layouts).pieces).flatMap((p) =>
      p.anchor === null ? [] : [[p.anchor, p] as const],
    ),
  );

const NEAR_EDGE = /^(?:drawn |words drawn at )/u;

/**
 * Where each piece a written line moved or sized is drawn now, when that is near a slide's edge: the fact its line in
 * the new layout shows, so a margin is checked without a drawing.
 */
export function drawnNow(disk: Layout, written: readonly Change[]): string[] {
  const moved = new Set(
    written.flatMap((c) =>
      isHeight(c) || (c.tool === "deck.place" && !("row" in c.op) && !("copy" in c.op))
        ? c.anchors.map((a) => `{${a}} `)
        : [],
    ),
  );
  if (moved.size === 0) return [];
  return disk.base.slides.flatMap((s) =>
    (disk.files.get(s.file)?.text ?? "").split("\n").flatMap((l) => {
      const t = l.trim();
      const head = t.split(" · ")[0] ?? "";
      const a = /^\{[a-z0-9]+\} /u.exec(t)?.[0];
      if (a === undefined || !moved.has(a)) return [];
      const facts = (t.split(": ")[0] ?? "").split(" · ").filter((f) => NEAR_EDGE.test(f));
      return facts.length === 0 ? [] : [`- ${s.file} ${head}: ${facts.join("; ")}`];
    }),
  );
}

/**
 * A table frame refit to its rows' own height, which its line before named (`rows N in high`), nothing else moved: a
 * viewer draws a table at its rows' heights, so the drawing is the same.
 */
function toRows(before: PieceNode, now: InchBox): boolean {
  const rows = before.facts
    .map((f) => /^rows (\d+(?:\.\d+)?) in high$/u.exec(f)?.[1])
    .find((v) => v !== undefined);
  const b = before.box;
  return (
    rows !== undefined &&
    b !== null &&
    sameInch(b.x, now.x) &&
    sameInch(b.y, now.y) &&
    sameInch(b.w, now.w) &&
    Math.abs(Number(rows) - now.h) < 0.011
  );
}

const DRAWN_THE_SAME =
  " (its rows' own height: a viewer draws the table the same, and nothing is to be done)";

/**
 * Each refit frame on the slides the save wrote, as a receipt line with its box before and after; `led`: the connectors
 * that followed the pieces they join, which the receipt counts (arrows-led.ts).
 */
export function refitsOf(
  base: DeckBase,
  disk: Layout,
  written: readonly Change[],
  touched: ReadonlySet<string>,
  led: ReadonlySet<string>,
): string[] {
  const out: string[] = [];
  for (const s of disk.base.slides.filter((x) => touched.has(x.anchor))) {
    const was = base.slides.find((x) => x.anchor === s.anchor);
    if (was === undefined) continue;
    const before = byAnchor(base.files[was.file] ?? "", base);
    const after = byAnchor(disk.files.get(s.file)?.text ?? "", disk.base);
    const placed = placedBy(written, before);
    if (placed.has(s.anchor)) continue;
    for (const [a, p] of after) {
      const b = before.get(a);
      if (b?.box == null || p.box === null || placed.has(a) || led.has(a) || sameBox(b.box, p.box)) continue;
      const kept = toRows(b, p.box) ? DRAWN_THE_SAME : "";
      out.push(`- ${s.file} {${a}} ${p.label}: ${boxText(b.box)} → ${boxText(p.box)}${kept}`);
    }
  }
  return out;
}
