// A piece whose line breaks the folder cannot know: a face measured with a substitute's metrics, other approximate
// widths, or a shape whose text area it does not know. PowerPoint may wrap such a piece's words a line more than the
// folder does, so its line says so and its room is counted with that line, on the side its anchor grows: past a
// slide's edge, or over another piece's words or ink, it is a fault to clear, named with the move that clears it;
// within a quarter inch of an edge, the distance is named. Where every substitute is measured wider than its face,
// PowerPoint draws no more lines: the line says so and counts none more.
import type { Box, Emu } from "@agentic-office/types";
import {
  fitShare,
  textAreaInset,
  union,
  type BodyFit,
  type PieceExtent,
} from "@agentic-office/service/core/fit";
import { geometryWord } from "@agentic-office/service/core/pieces";
import type { DeckModel, PieceModel, SlideModel } from "@agentic-office/service/core/pml";
import type { DeckBase, Layout } from "./folder.ts";
import { clears, factFor, overFacts, type Drawing } from "./over.ts";
import { moveAllowance } from "./fit-facts.ts";
import { reachByKey, sinceSave, type Overlap } from "./overlaps.ts";

/** A quarter inch, as drawn.ts names a piece near an edge. */
const NEAR = 228_600;
const inch = (emu: number): string => (emu / 914_400).toFixed(2);
/** The fact that says a piece's breaks are unsure, and the start of each fact that counts a line more. */
const UNSURE = "line breaks unsure here";
const LINE_MORE = "with a line more, ";

export interface Unsure {
  readonly deck: DeckModel;
  readonly slide: SlideModel;
  /** What the slide's layout and master draw behind its pieces (over.ts). */
  readonly behind: readonly Drawing[];
  /** The words and ink of the slide's pieces other than this one. */
  readonly others: (p: PieceModel) => readonly Drawing[];
}

/**
 * Whether measured widths off by a substitute's spread could add a line: a body that wraps, with a paragraph of more
 * than one line or a line past that share of its column. A short label on one line takes no line more.
 */
function couldWrap(body: BodyFit, share: number = fitShare("approximate")): boolean {
  const { lines, settings: s, widest } = body.layout;
  if (s === null || s.wrap === "none") return false;
  if (lines.some((n) => n > 1)) return true;
  const column = (body.box.w - s.insets.l - s.insets.r - (s.columns - 1) * s.gap) / s.columns;
  return widest > share * column;
}

/** The share of its box the narrowest text area of a shape PowerPoint draws takes: a diamond's, half of it. */
const LEAST_AREA = 0.5;

/** Why the folder cannot know the piece's breaks, or null when it can. */
function whyOf(p: PieceModel, body: BodyFit): string | null {
  if (textAreaInset(p, p.box.w, p.box.h) === null && couldWrap(body, LEAST_AREA))
    return `the text area of a ${geometryWord(p.geometry ?? "custom")} is not known here`;
  if (body.layout.metrics === "measured" || !couldWrap(body)) return null;
  const subs = body.layout.faces.filter((f) => f.status === "substitute");
  // No substitute: a character the face has no advance for, or a run whose look is not computed (measure.ts).
  if (subs.length === 0) return "its widths are approximate here";
  return subs
    .map((f) => `${f.name} is measured with ${f.drawnWith.replace(/\s+[\d.]+$/u, "")}`)
    .join(", ");
}

/** The line a piece's words may take more, on each side its anchor grows: below for a top anchor, both for centred. */
function linesMore(words: readonly Box[], anchor: string): Box[] {
  const all = union(words);
  const first = words[0];
  const last = words.at(-1);
  if (all === null || first === undefined || last === undefined) return [];
  const band = (y: number, h: number): Box => ({
    x: all.x,
    y: Math.round(y) as Emu,
    w: all.w,
    h: Math.round(h) as Emu,
  });
  if (anchor === "b") return [band(all.y - first.h, first.h)];
  if (anchor === "ctr")
    return [band(all.y - last.h / 2, last.h / 2), band(all.y + all.h, last.h / 2)];
  return [band(all.y + all.h, last.h)];
}

const SIDES = ["left", "top", "right", "bottom"] as const;
const AWAY: Readonly<Record<(typeof SIDES)[number], string>> = {
  left: "right",
  top: "down",
  right: "left",
  bottom: "up",
};

/** Each edge a line more brings the words past, or nearer than a quarter inch to. */
function edgeFacts(u: Unsure, p: PieceModel, before: Box, after: Box): string[] {
  const { cx, cy } = u.deck.size;
  const gaps = (b: Box): number[] => [b.x, b.y, cx - b.x - b.w, cy - b.y - b.h];
  const [was, now] = [gaps(before), gaps(after)];
  return SIDES.flatMap((side, k) => {
    const d = now[k] ?? 0;
    if (d >= (was[k] ?? 0) || d >= NEAR) return [];
    if (d >= 0) return [`${LINE_MORE}its words end ${inch(d)} in from the ${side} edge`];
    const move = clears(u.deck, u.slide, p, AWAY[side], -d);
    return [`${LINE_MORE}its words end ${inch(-d)} in past the ${side} edge, ${move}`];
  });
}

/** The facts of a piece whose breaks are unsure: why, and where a line more would put its words. */
export function unsureFacts(u: Unsure, p: PieceModel, body: BodyFit, e: PieceExtent): string[] {
  const why = e.text === null ? null : whyOf(p, body);
  if (why === null) return [];
  if (body.layout.wider && textAreaInset(p, p.box.w, p.box.h) !== null)
    // No fact holds ": ", which starts a piece line's words.
    return [`${UNSURE} (measured with a wider face, so no more lines than shown)`];
  const more = e.turned ? [] : linesMore(e.words, body.layout.settings?.anchor ?? "t");
  const before = union(e.words);
  const after = union([...e.words, ...more]);
  if (more.length === 0 || before === null || after === null) return [`${UNSURE} (${why})`];
  // A drawing its words are already over is the engine's fault, or the design, not the line more's.
  const clear = (d: Drawing): boolean => factFor(u.deck, u.slide, p, e.words, d) === null;
  const over = [
    ...overFacts(u.deck, u.slide, p, { ...e, words: more }, u.behind.filter(clear)),
    ...u
      .others(p)
      .filter(clear)
      .flatMap((d) => factFor(u.deck, u.slide, p, more, d) ?? []),
  ];
  return [
    `${UNSURE} (${why})`,
    ...edgeFacts(u, p, before, after),
    ...over.map((f) => `${LINE_MORE}${f}`),
  ];
}

const PIECE = /^ *(\{([a-z0-9]+)\} .*?) · x [\d.-]+ y /u;
/** One fault, whatever its distances and move: the edge it passes, or the drawing it runs over. */
const keyOf = (fact: string): string =>
  fact
    .replace(/ at x [^,]*/u, "")
    .replace(/\d+\.\d\d/gu, "N")
    .split(", ")
    .slice(0, 2)
    .join(", ");

/** The faults a line more makes on a slide file's pieces, each with its piece and its key. */
export function lineMoreIn(text: string): Overlap[] {
  return text.split("\n").flatMap((l, i) => {
    const m = PIECE.exec(l);
    if (m === null) return [];
    // A piece's own words follow its facts after ": ", which no fact holds.
    const facts = (l.split(": ")[0] ?? "").split(" · ");
    return facts
      .filter((f) => f.startsWith(LINE_MORE) && / clears? it$/u.test(f))
      .map((f) => ({
        piece: m[1] ?? "",
        key: `${m[2] ?? ""}>${keyOf(f)}`,
        text: f,
        line: i + 1,
      }));
  });
}

/** The receipt's lines for those faults on the slides a save touched, each marked when this save made it or worse. */
export function lineMoreLines(
  base: DeckBase,
  layout: Layout,
  touched: ReadonlySet<string>,
): string[] {
  return layout.base.slides
    .filter((s) => touched.has(s.anchor))
    .flatMap((s) => {
      const was = base.slides.find((b) => b.anchor === s.anchor)?.file;
      const before = was === undefined ? "" : (base.files[was] ?? "");
      const now = layout.files.get(s.file)?.text ?? "";
      const had = reachByKey(lineMoreIn(before));
      const allow = moveAllowance(before, now);
      return lineMoreIn(now).map(
        (f) => `- ${s.file} ${f.piece}: ${f.text}${sinceSave(had.get(f.key), f.text, allow(f.key, f.text))}`,
      );
    });
}
