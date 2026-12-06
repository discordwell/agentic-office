// Where a new table or new shapes go when the call sends no box: the place of the empty content placeholder the
// call names or the slide holds, obj before tbl before body, which they then take; else the master's content
// area, its body placeholder's box.
import type { Box } from "@agentic-office/types";
import { masterOf, type PieceModel } from "../pml/index.ts";
import { unitAt, type Unit } from "./units.ts";
import type { DeckWork } from "./work.ts";

export type SlideUnit = Extract<Unit, { kind: "slide" }>;
export type PieceUnit = Extract<Unit, { kind: "piece" | "member" }>;

const CONTENT: readonly string[] = ["obj", "tbl", "body"];
export const isEmptyContent = (p: PieceModel, types: readonly string[] = CONTENT): boolean =>
  p.kind === "text" &&
  p.placeholder !== null &&
  types.includes(p.placeholder.type) &&
  (p.text?.paragraphs.every((x) =>
    x.runs.every((r) => r.kind === "text" && r.text.trim() === ""),
  ) ??
    true);

/** The slide's empty placeholder of the first of `types` it holds: obj before tbl before body by default. */
export function emptyContent(
  w: DeckWork,
  s: SlideUnit,
  types: readonly string[] = CONTENT,
): PieceUnit | null {
  const at = types.flatMap((type) =>
    s.slide.pieces.flatMap((p, i) =>
      isEmptyContent(p, types) && p.placeholder?.type === type ? [i] : [],
    ),
  )[0];
  const anchor = at === undefined ? null : w.bound.anchorOf(s.slide.key, "piece", [at]);
  const u = anchor === null ? null : unitAt(w.bound, anchor);
  return u?.ok === true && u.value.kind === "piece" ? u.value : null;
}

export function slideOf(w: DeckWork, u: Unit): SlideUnit | null {
  const anchor = w.bound.anchorOf(u.slide.key, "slide", []);
  const r = anchor === null ? null : unitAt(w.bound, anchor);
  return r?.ok === true && r.value.kind === "slide" ? r.value : null;
}

export interface Placed {
  readonly slide: SlideUnit;
  /** The empty placeholder whose place it takes; null for a box sent or the content area. */
  readonly placeholder: PieceUnit | null;
  readonly box: Box;
  readonly where: string;
}

/** Where a piece the call places goes, or null when the call names neither a slide nor an empty content placeholder. */
export function placeOf(
  w: DeckWork,
  u: Unit,
  sent: Box | null,
  types: readonly string[] = CONTENT,
): Placed | "wrong" | "none" {
  const slide = slideOf(w, u);
  if (slide === null) return "wrong";
  if (u.kind === "piece" && isEmptyContent(u.piece, types))
    return { slide, placeholder: u, box: sent ?? u.piece.box, where: "in the content placeholder" };
  if (u.kind !== "slide") return "wrong";
  if (sent !== null) return { slide, placeholder: null, box: sent, where: "in the box sent" };
  const ph = emptyContent(w, slide, types);
  if (ph !== null)
    return { slide, placeholder: ph, box: ph.piece.box, where: "in the content placeholder" };
  const area = masterOf(w.state.deck, u.slide)?.placeholders.find((p) => p.type === "body")?.box;
  return area == null
    ? "none"
    : { slide, placeholder: null, box: area, where: "in the content area" };
}
