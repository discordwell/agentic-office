// A new drawing: `drawing · x … y … w … h …` over lines of SVG, one unit a point, which its add writes as native shapes
// in one group. Its first fault of form is named by its line and nothing of it is written; what no native shape is, a
// filter, a picture, is named under the receipt's line of it, and the rest is drawn.
import { readSvg } from "@agentic-office/service/core/drawing";
import { plainOf, type PieceNode } from "@agentic-office/service/ao/deck";
import type { BlockCtx } from "./blocks.ts";
import { centredSaid } from "./centred.ts";
import { change, type At, type Change, type Problem } from "./change.ts";
import { isMeasured } from "./facts.ts";
import { pieceKey } from "./new-piece.ts";
import { clausesOf } from "./stray.ts";

/** The lines of SVG under a drawing's line, and one typed after its colon. */
function typedOf(p: PieceNode): readonly { readonly text: string; readonly line: number }[] {
  const own = (p.text ?? "").trim();
  return own === "" ? p.drawn : [{ text: own, line: p.line }, ...p.drawn];
}

/** The name a drawing's line gives it, `drawing "The river"` or `drawing · The river`. */
function nameOn(p: PieceNode): string | null {
  const after = p.label.split(" · ")[0]?.replace(/^drawing\b/u, "") ?? "";
  const words = [after, ...clausesOf(p).filter((x) => !isMeasured(x))].map((x) => x.trim().replace(/^"(.*)"$/u, "$1"));
  return words.find((x) => x !== "") ?? null;
}

const NO_SVG =
  "a new drawing's shapes go on the lines under it, two spaces in, as SVG elements in points from its box's top left: `<rect x=\"0\" y=\"0\" width=\"72\" height=\"36\" fill=\"accent1\"/>`";

/** What the receipt says under a drawing's line: the lines of it left out, and the alt text it lacks. */
function leftSaid(typed: ReturnType<typeof typedOf>, left: readonly { readonly line: number; readonly what: string }[], alt: string): string {
  return [
    ...left.map((l) => `line ${typed[l.line - 1]?.line ?? "?"}: ${l.what}`),
    ...(alt === "" ? ["say what it shows, for people who cannot see it, on its `alt:` line"] : []),
  ].join("\n  ");
}

export function drawingChange(c: BlockCtx, at: At, p: PieceNode, problems: Problem[]): Change[] {
  const typed = typedOf(p);
  const svg = typed.map((l) => l.text).join("\n");
  if (svg.trim() === "") {
    problems.push({ at, why: NO_SVG });
    return [];
  }
  // Read here for its faults and what it leaves out, by their lines in the file; its words are measured on the slide.
  const read = readSvg(svg, { size: null, ascent: 1, measure: () => 0 });
  if (!read.ok) {
    problems.push({ at: { ...at, line: typed[read.line - 1]?.line ?? p.line }, why: `the drawing is not written: ${read.why}` });
    return [];
  }
  const alt = plainOf(p.alt?.text ?? read.drawing.shows ?? "").trim();
  const name = nameOn(p) ?? read.drawing.name;
  const box = p.box === null ? {} : { at: { x: p.box.x, y: p.box.y, w: p.box.w, h: p.box.h } };
  const then = leftSaid(typed, read.drawing.left, alt);
  const add = change(
    at,
    `a drawing${name === null ? "" : ` "${name}"`} added as shapes in one group${centredSaid(p.box)}`,
    "deck.shapes",
    { add: c.slide, svg, alt, ...(name === null ? {} : { group: name }), ...box },
    [c.slide],
    c.slide,
    c.after,
  );
  return [{ ...add, makes: pieceKey(c.file, p.line), ...(then === "" ? {} : { then }) }];
}
