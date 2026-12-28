// A piece's words laid out as they would stand in a box once they are let wrap.
import type { Box } from "@agentic-office/types";
import { layoutBody, packMetrics, type BodyLayout } from "@agentic-office/service/core/fit";
import type { DeckModel, PieceModel, SlideModel, TextBody } from "@agentic-office/service/core/pml";

/** The pieces with the words of the one at `path` let wrap. */
const wrapping = (ps: readonly PieceModel[], [at, ...in_]: readonly number[]): PieceModel[] =>
  ps.map((p, k) => {
    if (k !== at) return p;
    if (in_.length > 0) return { ...p, children: wrapping(p.children, in_) };
    return p.text === null ? p : { ...p, text: { ...p.text, bodyPr: { ...p.text.bodyPr, wrap: "square" } } };
  });

/** The words of the piece at `path` in `box`, wrapped whatever the piece says. */
export const wrappedIn = (deck: DeckModel, slide: SlideModel, path: readonly number[], text: TextBody, box: Box): BodyLayout =>
  layoutBody(text, box, deck, { ...slide, pieces: wrapping(slide.pieces, path) }, { piece: path }, packMetrics());
