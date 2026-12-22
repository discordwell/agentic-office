// What a slide's piece draws round its words, for the place a new layout has in its stead: its own geometry, fill and
// line, and for a slide's placeholder those its layout's or its master's gives it, since the new layout has neither's.
// A fill or a line that only its style gives is written out, as a placeholder takes no style from its layout.
import type { PartName } from "@agentic-office/types";
import type { PartPlan } from "../deck-write/parts.ts";
import { layoutOf, masterOf, matchPlaceholder, type DeckModel } from "../pml/index.ts";
import type { Seen } from "./seen.ts";

/** A part of a look, as `part` writes it. */
export interface Drawn {
  readonly part: PartName;
  readonly xml: string;
}
export interface PlaceLook {
  /** Its geometry, fill, line and effects, in the order p:spPr has them. */
  readonly parts: readonly Drawn[];
  /** Whether it draws a fill or a line. */
  readonly draws: boolean;
  /** Whether its outline is a plain box. */
  readonly plain: boolean;
}

const XFRM = /<a:xfrm\b[^>]*?(?:\/>|>[\s\S]*?<\/a:xfrm>)/u;
const GEOMETRY = /<a:(prstGeom|custGeom)\b[\s\S]*?<\/a:\1>|<a:prstGeom\b[^>]*\/>/u;
const LINE = /<a:ln\b[^>]*?\/>|<a:ln\b[^>]*>[\s\S]*?<\/a:ln>/u;
const FILL = /<a:(solidFill|gradFill|blipFill|pattFill)\b[\s\S]*?<\/a:\1>|<a:(?:noFill|grpFill)\b[^>]*\/>/u;
const EFFECTS = /<a:(effectLst|effectDag)\b(?:[^>]*\/>|[\s\S]*?<\/a:\1>)/u;
/** Each part of a look and what stands before it that may hold one like it: a line has a fill of its own. */
const KINDS = [
  [GEOMETRY, null],
  [FILL, LINE],
  [LINE, null],
  [EFFECTS, null],
] as const;
const WIDTHS: Readonly<Record<string, number>> = { 1: 6350, 2: 12_700, 3: 19_050 };

const styled = (style: string, ref: "fillRef" | "lnRef"): { readonly idx: string; readonly colour: string } | null => {
  const [, idx = "0", colour = ""] = new RegExp(`<a:${ref} idx="(\\d+)">([\\s\\S]*?)</a:${ref}>`, "u").exec(style) ?? [];
  return idx === "0" || colour === "" ? null : { idx, colour };
};
/** The fill or the line of a p:style, as a shape states one. */
function ofStyle(kind: RegExp, style: string): string {
  if (kind === FILL) {
    const fill = styled(style, "fillRef");
    return fill === null ? "" : `<a:solidFill>${fill.colour}</a:solidFill>`;
  }
  const line = kind === LINE ? styled(style, "lnRef") : null;
  return line === null ? "" : `<a:ln w="${WIDTHS[line.idx] ?? 6350}"><a:solidFill>${line.colour}</a:solidFill></a:ln>`;
}

export function placeLook(plan: PartPlan, deck: DeckModel, s: Seen): PlaceLook {
  const read = (part: PartName, src: Seen["piece"]["src"]): { readonly part: PartName; readonly own: string; readonly style: string } => {
    const xml = plan.tokens(part).source.slice(src.from, src.to);
    const own = /<p:spPr\b[^>]*>([\s\S]*?)<\/p:spPr>/u.exec(xml)?.[1] ?? "";
    return { part, own: own.replace(XFRM, ""), style: /<p:style>[\s\S]*?<\/p:style>/u.exec(xml)?.[0] ?? "" };
  };
  const [layout, master] = [layoutOf(deck, s.slide), masterOf(deck, s.slide)];
  const from = s.piece.placeholder === null ? null : matchPlaceholder(layout, master, s.piece.placeholder);
  const givers = [
    read(s.slide.part, s.piece.src),
    ...(from?.layout == null || layout === null ? [] : [read(layout.part, from.layout.src)]),
    ...(from?.master == null || master === null ? [] : [read(master.part, from.master.src)]),
  ];
  const parts = KINDS.flatMap(([kind, before]): Drawn[] => {
    for (const g of givers) {
      const stated = kind.exec(before === null ? g.own : g.own.replace(before, ""))?.[0] ?? ofStyle(kind, g.style);
      if (stated !== "") return [{ part: g.part, xml: stated }];
    }
    return [];
  });
  const shape = parts.find((p) => GEOMETRY.test(p.xml) && !p.xml.startsWith("<a:ln"))?.xml ?? "";
  return {
    parts,
    draws: parts.some((p) => p.xml !== shape && /^<a:(?!noFill|grpFill|effect)/u.test(p.xml) && (!p.xml.startsWith("<a:ln") || /<a:(?:solid|grad|patt)Fill/u.test(p.xml))),
    plain: shape === "" || shape.includes('prst="rect"'),
  };
}
