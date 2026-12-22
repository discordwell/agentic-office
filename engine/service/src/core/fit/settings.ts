// The body settings layout reads: a piece's a:bodyPr through its layout and master placeholders and the defaults; a
// table cell's a:tcPr insets, anchor and text direction, which wrap and never autofit; and the notes body's own
// a:bodyPr with the defaults.
import { effectiveBody, pieceAt, type TextAt } from "../pml/index.ts";
import type { BodyProps, DeckModel, SlideModel, TextBody } from "../pml/index.ts";

export interface BodySettings {
  readonly insets: {
    readonly l: number;
    readonly t: number;
    readonly r: number;
    readonly b: number;
  };
  readonly anchor: "t" | "ctr" | "b" | "just" | "dist";
  readonly wrap: "square" | "none";
  readonly columns: number;
  readonly gap: number;
  readonly autofit: NonNullable<BodyProps["autofit"]>;
  readonly vert: string;
  readonly warp: string | null;
}

/** Text directions that turn Latin words a quarter: the others stand letters one under another. */
const UPRIGHT: ReadonlySet<string> = new Set(["vert", "vert270", "eaVert"]);
export const isUpright = (s: BodySettings): boolean => UPRIGHT.has(s.vert);

const INSET = { l: 91_440, t: 45_720, r: 91_440, b: 45_720 } as const;

function fromBody(b: BodyProps): BodySettings {
  return {
    insets: {
      l: b.insets.l ?? INSET.l,
      t: b.insets.t ?? INSET.t,
      r: b.insets.r ?? INSET.r,
      b: b.insets.b ?? INSET.b,
    },
    anchor: b.anchor ?? "t",
    wrap: b.wrap ?? "square",
    columns: Math.max(b.columns ?? 1, 1),
    gap: b.columnGap ?? 0,
    autofit: b.autofit ?? { kind: "none" },
    vert: b.vert ?? "horz",
    warp: b.warp,
  };
}

export function bodySettings(
  deck: DeckModel,
  slide: SlideModel,
  at: TextAt,
  body: TextBody,
): BodySettings {
  if ("notes" in at) return fromBody(body.bodyPr);
  const piece = pieceAt(slide.pieces, at.piece);
  if (at.cell === undefined)
    return fromBody(piece === null ? body.bodyPr : effectiveBody(deck, slide, piece));
  const cell = piece?.table?.rows[at.cell[0]]?.cells[at.cell[1]];
  const i = cell?.insets;
  return {
    ...fromBody(body.bodyPr),
    insets: {
      l: i?.l ?? INSET.l,
      t: i?.t ?? INSET.t,
      r: i?.r ?? INSET.r,
      b: i?.b ?? INSET.b,
    },
    anchor: cell?.anchor ?? "t",
    wrap: "square",
    autofit: { kind: "none" },
    vert: cell?.vert ?? "horz",
  };
}
