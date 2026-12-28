// The lines of the pieces a save added or placed itself, as the folder now holds them, each with its file and line,
// so the next edit finds a new piece's line, or a line the save rewrote with its anchor and box, without a search.
import {
  allPieces,
  parseSlide,
  type InchBox,
  type PieceNode,
} from "@agentic-office/service/ao/deck";
import { sameBox } from "./change.ts";
import { knownOf, type DeckBase, type Layout } from "./folder.ts";

/** At most this many lines are printed; the rest are counted. */
const LISTED = 20;
/** A line longer than this is cut: its anchor and box come first. */
const LONG = 240;

const piecesOf = (text: string, base: DeckBase): PieceNode[] =>
  allPieces(parseSlide(text, knownOf(base), base.layouts).pieces);

/** A group new with its pieces is told by its own line, which says where theirs stand: they follow it in its file. */
function madeWith(g: PieceNode, isNew: (p: PieceNode) => boolean): readonly PieceNode[] {
  const under = allPieces(g.members);
  return under.length > 0 && isNew(g) && under.every(isNew) ? under : [];
}
const linesOf = (under: readonly PieceNode[]): string =>
  under.length < 2
    ? under.map((p) => ` (its piece: line ${p.line})`).join("")
    : ` (its ${under.length} pieces: lines ${under[0]?.line ?? 0} to ${under.at(-1)?.line ?? 0})`;

/** A piece a save added or placed itself: its line of the folder, a long one cut, and where a new group's pieces stand. */
export interface PlacedPiece {
  readonly anchor: string;
  readonly file: string;
  readonly line: number;
  readonly shown: string;
  readonly pieces: string;
}

/**
 * Each piece on the slides the save wrote that is new since the layout before, or whose box the file holds otherwise
 * than the agent's line wrote it (a box the save worked out, or a frame it refit). `now`: a slide file's text as the
 * folder holds it, the lines a save kept unwritten included. `onlyNew`: after a new slide size, whose own lines name the
 * pieces the layouts refit, only the new pieces. `led`: the connectors that followed the pieces they join, which the
 * receipt counts (arrows-led.ts).
 */
export function placedPieces(
  base: DeckBase,
  mine: ReadonlyMap<string, string>,
  disk: Layout,
  touched: ReadonlySet<string>,
  now: (file: string) => string,
  { onlyNew, led }: { readonly onlyNew: boolean; readonly led: ReadonlySet<string> },
): PlacedPiece[] {
  const held = new Set(base.pieces);
  const asked = new Map<string, InchBox>();
  for (const [file, text] of mine)
    if (file.startsWith("slides/"))
      for (const p of piecesOf(text, base))
        if (p.anchor !== null && p.box !== null) asked.set(p.anchor, p.box);
  const out: PlacedPiece[] = [];
  for (const s of disk.base.slides.filter((x) => touched.has(x.anchor))) {
    const text = now(s.file);
    const lines = text.split("\n");
    const told = new Set<PieceNode>();
    for (const p of piecesOf(text, disk.base)) {
      if (p.anchor === null || p.box === null || told.has(p)) continue;
      const wrote = asked.get(p.anchor);
      if (led.has(p.anchor)) continue;
      if (held.has(p.anchor) && (onlyNew || wrote === undefined || sameBox(wrote, p.box))) continue;
      const line = (lines[p.line - 1] ?? "").trim();
      const under = madeWith(p, (x) => x.anchor !== null && !held.has(x.anchor));
      for (const m of under) told.add(m);
      const cut = line.length > LONG ? `${line.slice(0, LONG - 1)}…` : line;
      out.push({ anchor: p.anchor, file: s.file, line: p.line, shown: cut, pieces: linesOf(under) });
    }
  }
  return out;
}

/** Those pieces as a receipt lists them, `- file line N: line`. */
export function placedLines(placed: readonly PlacedPiece[]): string[] {
  const out = placed.map((p) => `- ${p.file} line ${p.line}: ${p.shown}${p.pieces}`);
  return out.length > LISTED
    ? [...out.slice(0, LISTED), `- and ${out.length - LISTED} more, each in its slide's file`]
    : out;
}
