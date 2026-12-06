// The lines of the pieces a save added or placed itself, as the folder now holds them, each with its file and line,
// so the next edit finds a new piece's line, or a line the save rewrote with its anchor and box, without a search.
import {
  allPieces,
  parseSlide,
  type InchBox,
  type PieceNode,
} from "@agentic-office/service/ao/deck";
import { sameInch } from "./change.ts";
import { knownOf, type DeckBase, type Layout } from "./folder.ts";

/** At most this many lines are printed; the rest are counted. */
const LISTED = 20;
/** A line longer than this is cut: its anchor and box come first. */
const LONG = 240;

const same = (a: InchBox, b: InchBox): boolean =>
  sameInch(a.x, b.x) && sameInch(a.y, b.y) && sameInch(a.w, b.w) && sameInch(a.h, b.h);

const piecesOf = (text: string, base: DeckBase): PieceNode[] =>
  allPieces(parseSlide(text, knownOf(base), base.layouts).pieces);

/**
 * Each piece on the slides the save wrote that is new since the layout before, or whose box the file holds otherwise
 * than the agent's line wrote it (a box the save worked out, or a frame it refit), as `- file line N: line`. `now`:
 * a slide file's text as the folder holds it, the lines a save kept unwritten included. `onlyNew`: after a new slide
 * size, whose own lines name the pieces the layouts refit, only the new pieces.
 */
export function placedLines(
  base: DeckBase,
  mine: ReadonlyMap<string, string>,
  disk: Layout,
  touched: ReadonlySet<string>,
  now: (file: string) => string,
  onlyNew = false,
): string[] {
  const held = new Set(base.pieces);
  const asked = new Map<string, InchBox>();
  for (const [file, text] of mine)
    if (file.startsWith("slides/"))
      for (const p of piecesOf(text, base))
        if (p.anchor !== null && p.box !== null) asked.set(p.anchor, p.box);
  const out: string[] = [];
  for (const s of disk.base.slides.filter((x) => touched.has(x.anchor))) {
    const text = now(s.file);
    const lines = text.split("\n");
    for (const p of piecesOf(text, disk.base)) {
      if (p.anchor === null || p.box === null) continue;
      const wrote = asked.get(p.anchor);
      if (held.has(p.anchor) && (onlyNew || wrote === undefined || same(wrote, p.box))) continue;
      const line = (lines[p.line - 1] ?? "").trim();
      out.push(
        `- ${s.file} line ${p.line}: ${line.length > LONG ? `${line.slice(0, LONG - 1)}…` : line}`,
      );
    }
  }
  return out.length > LISTED
    ? [...out.slice(0, LISTED), `- and ${out.length - LISTED} more, each in its slide's file`]
    : out;
}
