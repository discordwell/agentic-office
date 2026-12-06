// Planted layout defects: a body that overflows its box with autofit off, a shrink body whose stored 100% scale no
// longer fits its text, a filled callout over a body's text, a text box past the right edge and one wholly off the
// slide. Every body is in the theme's fonts, which the metric table holds, so the bench's geometry reads each defect
// as measured, not approximate.
import { draw } from "../../xlsx/random.ts";
import type { Planted } from "../fixture.ts";
import { box, type GDeck, type GPara } from "../model.ts";
import { briefing } from "./briefing.ts";
import { addPieces, slidesWith, withPiece } from "./edit.ts";
import { para } from "./words.ts";

const LONG = [
  "Council asked for a phased plan that spreads the increase over three budget years and protects fixed-income households",
  "Staff compared the proposed rate with eight neighbouring counties and found it in the lower half for a typical home",
  "Credits for on-site detention reduce the fee for commercial parcels that hold their own runoff during storms",
  "The capital plan replaces the oldest corrugated pipes first, starting with the four corridors that failed in 2025",
  "A citizen advisory group will review the first year of revenue and recommend changes before the second reading",
  "The permit requires sampling at every major outfall, with results posted on the county website each quarter",
  "Low-income assistance covers half of the fee for households already enrolled in the water bill discount program",
  "Bond coverage stays above the policy minimum of 1.25 times in every year of the five-year forecast",
];

const long = (n: number, from: number): GPara[] =>
  Array.from({ length: n }, (_, i) => para(LONG[(from + i) % LONG.length] ?? ""));

export function defects(o: { readonly seed: number }): {
  readonly deck: GDeck;
  readonly planted: readonly Planted[];
} {
  const d = draw(o.seed ^ 0xdef);
  let deck = briefing({ seed: o.seed, slides: 8, sectionHeaders: false });
  const bodies = d.shuffle(slidesWith(deck, ["Title and Content"], "Content Placeholder 2"));
  const two = slidesWith(deck, ["Two Content"], "Content Placeholder 2");
  const [over, shrink, cover] = bodies;
  const side = two[0];
  if (over === undefined || shrink === undefined || cover === undefined || side === undefined)
    throw new Error("a defects deck needs three bullet slides and a two-column slide");
  deck = withPiece(deck, over, "Content Placeholder 2", (p) =>
    p.kind === "shape" ? { ...p, body: { paras: long(8, d.int(0, 7)), autofit: "none" } } : p,
  );
  deck = withPiece(deck, shrink, "Content Placeholder 2", (p) =>
    p.kind === "shape"
      ? { ...p, body: { paras: long(9, d.int(0, 7)), autofit: "shrink", fontScale: 100 } }
      : p,
  );
  deck = addPieces(deck, cover, [
    {
      kind: "shape",
      name: "Callout 5",
      geom: "roundRect",
      fill: { slot: "accent2" },
      box: box(1.2, 2.1, 4.2, 1.0),
      body: {
        paras: [para("Up 12% since 2022", 1, { bold: true, color: { slot: "lt1" } })],
        anchor: "ctr",
      },
    },
  ]);
  deck = addPieces(deck, side, [
    {
      kind: "shape",
      name: "TextBox 6",
      textBox: true,
      box: box(12.6, 6.1, 1.8, 0.5),
      body: { paras: [para("See appendix", 1, { size: 14 })] },
    },
    {
      kind: "shape",
      name: "TextBox 7",
      textBox: true,
      box: box(13.6, 1.0, 2.4, 0.6),
      body: { paras: [para("Draft: numbers not final", 1, { size: 14 })] },
    },
  ]);
  const planted: Planted[] = [
    { kind: "overflow", slide: over + 1, piece: "Content Placeholder 2" },
    { kind: "stale_shrink", slide: shrink + 1, piece: "Content Placeholder 2" },
    { kind: "overlap", slide: cover + 1, pieces: ["Content Placeholder 2", "Callout 5"] },
    { kind: "off_slide", slide: side + 1, piece: "TextBox 6", wholly: false },
    { kind: "off_slide", slide: side + 1, piece: "TextBox 7", wholly: true },
  ];
  return { deck, planted: planted.sort((a, b) => a.slide - b.slide) };
}
