// A composed op's pieces as the planner uses them: each with its tone's colours, its fill and its paragraphs' colours
// resolved against the slide's theme (refused off the theme as deck.shapes refuses them), and its icon resolved to a
// Lucide name (refused with the nearest names when nothing matches).
import type { RefusalReason } from "@agentic-office/contracts";
import type { NewShape, PieceSlots, PieceTone } from "@agentic-office/types";
import { findIcons, resolveIcon } from "../../../icons/index.ts";
import type { SlideModel } from "../../../pml/index.ts";
import type { DeckWork } from "../../work.ts";
import { paintOf, type Paint } from "../paint.ts";
import type { Part } from "./grid.ts";
import { stepTone, toneOf, type Tone } from "./looks.ts";

export interface Piece {
  readonly j: number;
  readonly s: NewShape;
  readonly slots: PieceSlots;
  readonly tone: Tone;
  readonly fill: Paint;
  readonly colors: readonly (Paint | null)[];
  /** The Lucide name the piece's icon resolved to, and the word sent when it was not a name. */
  readonly icon: { readonly name: string; readonly sent: string | null } | null;
}

export const NO_SLOTS: PieceSlots = {
  order: [],
  label: null,
  heading: null,
  stat: null,
  icon: null,
  number: null,
  badge: null,
  chip: null,
  tone: null,
  bar: null,
};

const invalid = (
  path: string,
  problem: string,
  expected: string,
  mean: string | null = null,
): RefusalReason => ({
  code: "invalid_input",
  issues: [{ path, problem, expected, didYouMean: mean }],
});

function iconOf(slots: PieceSlots, path: string): Piece["icon"] | RefusalReason {
  if (slots.icon === null) return null;
  const r = resolveIcon(slots.icon);
  if (r === null) {
    const near = findIcons(slots.icon, 5);
    return invalid(
      `${path}.icon`,
      `"${slots.icon}" names no icon`,
      near.length === 0
        ? "a Lucide icon's name, such as wifi, clock or shield-check"
        : `one of ${near.join(", ")}`,
      near[0] ?? null,
    );
  }
  return { name: r.name, sent: r.exact ? null : slots.icon };
}

/**
 * Each piece of the op resolved, or the first refusal. `parts` gives each piece its part, for its default tone: a
 * timeline's none, else `house`, the deck's own boxes' tone (house.ts), else tint; on a block of the layout, `block`'s
 * look (block.ts).
 */
export function piecesOf(
  w: DeckWork,
  slide: SlideModel,
  shapes: readonly NewShape[],
  parts: readonly Part[],
  index: number,
  house: PieceTone | null,
  block: Tone | null,
): Piece[] | RefusalReason {
  const out: Piece[] = [];
  for (const p of parts)
    for (const j of p.pieces) {
      const s = shapes[j];
      if (s === undefined) continue;
      const slots = s.slots ?? NO_SLOTS;
      const path = `ops[${index}].pieces[${j}]`;
      const step = p.arrange === "timeline";
      const t: PieceTone = slots.tone ?? (step ? "none" : (house ?? "tint"));
      const sunk = slots.tone === null && s.fill === null ? block : null;
      const tone = sunk ?? (step ? stepTone(w, slide, t) : toneOf(w, slide, t));
      const fill =
        s.fill === null ? tone.fill : paintOf(w, slide, s.fill, `${path}.fill`, "fill", null);
      if (typeof fill !== "string" && "code" in fill) return fill;
      const colors: (Paint | null)[] = [];
      for (const [k, q] of s.paragraphs.entries()) {
        const c = q.color ?? s.color;
        const paint =
          c === null ? null : paintOf(w, slide, c, `${path}.text[${k}].color`, "color", null);
        if (paint !== null && typeof paint !== "string" && "code" in paint) return paint;
        colors.push(paint);
      }
      const icon = iconOf(slots, path);
      if (icon !== null && "code" in icon) return icon;
      out[j] = { j, s, slots, tone, fill, colors, icon };
    }
  return out;
}

/** The refusal of a part laid out as it cannot be: a join outside a row, a timeline of one step, a titled table. */
export function partProblem(parts: readonly Part[], index: number): RefusalReason | null {
  for (const [k, p] of parts.entries()) {
    const path = `ops[${index}].parts[${k}]`;
    if (p.table !== null || p.chart !== null) {
      if (p.title !== null)
        return invalid(
          `${path}.title`,
          "a title on a table or a chart",
          "a row's title, or the chart's own",
        );
      continue;
    }
    if (p.join !== null && p.arrange !== "row")
      return invalid(
        `${path}.join`,
        `a join in a ${p.arrange}`,
        'arrange "row" with it, or no join',
      );
    if (p.arrange === "timeline" && p.pieces.length < 2)
      return invalid(`${path}.shapes`, "a timeline of one step", "two steps or more");
    if (p.pieces.length === 0) return invalid(`${path}.shapes`, "no pieces", "one piece or more");
  }
  return null;
}
