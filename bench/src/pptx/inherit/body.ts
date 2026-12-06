// A text body's a:bodyPr facts (ECMA-376 Part 1): each from the body itself, then for a placeholder its matched
// layout placeholder's and master placeholder's, as the place chain matches them, then the standard's defaults:
// square wrap, insets of 0.1 in left and right and 0.05 in top and bottom, top anchor, one column, no autofit. A
// table cell's insets are its a:tcPr marL, marR, marT and marB, with the same defaults.
import type { Autofit, BodyProps, DeckRead, SlideRead } from "../reader/index.ts";
import { chainOf, layoutMatch, masterMatch, pieceAt, type TextAt } from "./chain.ts";

export interface EffectiveBody {
  readonly wrap: "square" | "none";
  readonly lIns: number;
  readonly tIns: number;
  readonly rIns: number;
  readonly bIns: number;
  readonly anchor: "t" | "ctr" | "b" | "just" | "dist";
  readonly vert: string;
  readonly numCol: number;
  readonly spcCol: number;
  readonly autofit: Autofit;
  readonly warp: string | null;
}

const DEFAULTS: EffectiveBody = {
  wrap: "square",
  lIns: 91_440,
  tIns: 45_720,
  rIns: 91_440,
  bIns: 45_720,
  anchor: "t",
  vert: "horz",
  numCol: 1,
  spcCol: 0,
  autofit: { kind: "none" },
  warp: null,
};

function merge(list: readonly BodyProps[]): EffectiveBody {
  const first = <K extends keyof BodyProps>(k: K): BodyProps[K] | undefined =>
    list.find((b) => b[k] !== undefined)?.[k];
  return {
    wrap: first("wrap") ?? DEFAULTS.wrap,
    lIns: first("lIns") ?? DEFAULTS.lIns,
    tIns: first("tIns") ?? DEFAULTS.tIns,
    rIns: first("rIns") ?? DEFAULTS.rIns,
    bIns: first("bIns") ?? DEFAULTS.bIns,
    anchor: first("anchor") ?? DEFAULTS.anchor,
    vert: first("vert") ?? DEFAULTS.vert,
    numCol: first("numCol") ?? DEFAULTS.numCol,
    spcCol: first("spcCol") ?? DEFAULTS.spcCol,
    autofit: first("autofit") ?? DEFAULTS.autofit,
    warp: first("warp") ?? null,
  };
}

export function effectiveBody(deck: DeckRead, slide: SlideRead, at: TextAt): EffectiveBody | null {
  const chain = chainOf(deck, slide, at);
  if (chain === null) return null;
  if ("piece" in at && at.cell !== undefined) {
    const cell = pieceAt(slide.pieces, at.piece)?.table?.rows[at.cell[0]]?.cells[at.cell[1]];
    const i = cell?.insets ?? {};
    const anchor = cell?.anchor;
    return merge([
      {
        ...(i.l === undefined ? {} : { lIns: i.l }),
        ...(i.r === undefined ? {} : { rIns: i.r }),
        ...(i.t === undefined ? {} : { tIns: i.t }),
        ...(i.b === undefined ? {} : { bIns: i.b }),
        ...(anchor === "t" || anchor === "ctr" || anchor === "b" ? { anchor } : {}),
      },
    ]);
  }
  const ph = chain.piece.placeholder;
  if (ph === null || chain.kind === "notes") return merge([chain.body.bodyPr]);
  const lay = layoutMatch(chain.layout, ph);
  const mph = masterMatch(chain.master, lay?.placeholder?.type ?? ph.type);
  return merge([chain.body.bodyPr, lay?.text?.bodyPr ?? {}, mph?.text?.bodyPr ?? {}]);
}
