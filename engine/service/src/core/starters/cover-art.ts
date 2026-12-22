// The graphics a new deck's title slide may carry: one motif each, drawn over the right third of the slide to its edges
// in the look's own colours, one shape of it in the colour that marks what to notice. A section slide draws the same
// motif in shades of its field, so a deck's dividers belong to its cover. All in inches, from the slide's top left.
import { IN, SLIDE_H, SLIDE_W } from "./pptx-master.ts";
import type { CoverTreatment } from "./pptx-themes.ts";

export const MOTIFS = [
  "tiles",
  "rings",
  "hills",
  "leaves",
  "columns",
  "dots",
  "peaks",
  "panel",
] as const;
export type Motif = (typeof MOTIFS)[number];

/** The colour that carries a motif, its tint, a deeper shade of the field, and the one shape to notice. */
type Tone = "full" | "tint" | "deep" | "mark";
/** A shape of a motif: a preset or a path of its own, its box, its tone, and a turn or mirror. */
interface Shape {
  readonly geom: string;
  readonly x: number;
  readonly y: number;
  readonly w: number;
  readonly h: number;
  readonly tone: Tone;
  readonly attrs?: string;
}

/** Where a cover's words end: no shape of a motif stands left of it within the height the words may take. */
export const WORDS_END: number = Math.round(8.78 * IN);

const W = SLIDE_W / IN;
const H = SLIDE_H / IN;

const preset = (name: string, adj: readonly (readonly [string, number])[] = []): string =>
  `<a:prstGeom prst="${name}"><a:avLst>${adj.map(([n, v]) => `<a:gd name="${n}" fmla="val ${v}"/>`).join("")}</a:avLst></a:prstGeom>`;
const ROUND = preset("roundRect", [["adj", 12_000]]);
const LEAF = preset("round2DiagRect", [
  ["adj1", 50_000],
  ["adj2", 0],
]);

/** A path drawn in a square or a box of `w` by `h` thousandths: `M x y`, `L x y`, `C` with three points, `Z`. */
function path(w: number, h: number, d: string): string {
  const at = (x: string | undefined, y: string | undefined): string => `<a:pt x="${x ?? 0}" y="${y ?? 0}"/>`;
  const steps = d.match(/[MLCZ][^MLCZ]*/gu) ?? [];
  const body = steps.map((s) => {
    const n = s.slice(1).trim().split(/\s+/u);
    if (s.startsWith("M")) return `<a:moveTo>${at(n[0], n[1])}</a:moveTo>`;
    if (s.startsWith("L")) return `<a:lnTo>${at(n[0], n[1])}</a:lnTo>`;
    if (s.startsWith("C"))
      return `<a:cubicBezTo>${at(n[0], n[1])}${at(n[2], n[3])}${at(n[4], n[5])}</a:cubicBezTo>`;
    return "<a:close/>";
  });
  return (
    '<a:custGeom><a:avLst/><a:gdLst/><a:ahLst/><a:cxnLst/><a:rect l="0" t="0" r="r" b="b"/>' +
    `<a:pathLst><a:path w="${w}" h="${h}">${body.join("")}</a:path></a:pathLst></a:custGeom>`
  );
}

/** A quarter disc in its box's lower right corner: the share of the way a cubic goes to draw a quarter circle. */
const QUARTER = path(1000, 1000, "M 1000 0 L 1000 1000 L 0 1000 C 0 448 448 0 1000 0 Z");

function tiles(): Shape[] {
  const rows: readonly (readonly (Tone | null)[])[] = [
    [null, "tint", "full"],
    ["tint", "full", "tint"],
    ["full", "tint", "mark"],
  ];
  const [side, gap] = [(3.2 - 0.36) / 3, 0.18];
  return rows.flatMap((row, r) =>
    row.flatMap((tone, c) =>
      tone === null
        ? []
        : [{ geom: ROUND, x: 9.23 + c * (side + gap), y: 2.15 + r * (side + gap), w: side, h: side, tone }],
    ),
  );
}

const rings = (): Shape[] =>
  (
    [
      [4.7, "full"],
      [3.525, "tint"],
      [2.35, "deep"],
      [1.175, "mark"],
    ] as const
  ).map(([r, tone]) => ({ geom: QUARTER, x: W - r, y: H - r, w: r, h: r, tone }));

const hills = (): Shape[] => [
  { geom: preset("ellipse"), x: 10.55, y: 2.35, w: 1.35, h: 1.35, tone: "mark" },
  { geom: path(1000, 300, "M 0 235 C 170 150 330 150 520 170 C 700 190 830 70 1000 20 L 1000 300 L 0 300 Z"), x: 0, y: H - 2.9, w: W, h: 2.9, tone: "full" },
  { geom: path(1000, 200, "M 0 90 C 160 150 300 170 470 90 C 660 0 820 60 1000 120 L 1000 200 L 0 200 Z"), x: 0, y: H - 1.75, w: W, h: 1.75, tone: "tint" },
  { geom: path(1000, 100, "M 0 20 C 200 0 380 90 600 70 C 780 50 900 20 1000 40 L 1000 100 L 0 100 Z"), x: 0, y: H - 0.8, w: W, h: 0.8, tone: "deep" },
];

function leaves(): Shape[] {
  const rows: readonly (readonly (readonly [Tone, boolean] | null)[])[] = [
    [null, ["tint", true], ["full", false]],
    [["full", true], ["tint", false], ["full", true]],
    [["tint", false], ["full", true], ["mark", false]],
    [["full", true], ["tint", false], ["full", true]],
    [null, ["full", true], ["tint", false]],
  ];
  const side = H / 5;
  return rows.flatMap((row, r) =>
    row.flatMap((cell, c) =>
      cell === null
        ? []
        : [{ geom: LEAF, x: W - (3 - c) * side + 0.05, y: r * side + 0.05, w: side - 0.1, h: side - 0.1, tone: cell[0], ...(cell[1] ? { attrs: ' flipH="1"' } : {}) }],
    ),
  );
}

const columns = (): Shape[] =>
  (
    [
      [1.3, "tint"],
      [2.1, "full"],
      [1.75, "tint"],
      [3.2, "full"],
      [4.6, "mark"],
    ] as const
  ).map(([h, tone], i) => ({ geom: preset("rect"), x: 9.0 + i * 0.87, y: H - h, w: 0.7, h, tone }));

function dots(): Shape[] {
  const [n, step] = [6, 0.72];
  return Array.from({ length: n * n }, (_, i) => [i % n, Math.floor(i / n)] as const).flatMap(([c, r]) => {
    const d = 0.12 + ((c + r) / (2 * n - 2)) * 0.46;
    const mark = c === 4 && r === 3;
    const tone: Tone = mark ? "mark" : (c + r) % 3 === 0 ? "tint" : "full";
    const [cx, cy] = [8.98 + c * step, 1.95 + r * step];
    return [{ geom: preset("ellipse"), x: cx - d / 2, y: cy - d / 2, w: d, h: d, tone }];
  });
}

const PEAK = path(1000, 1000, "M 500 0 L 1000 1000 L 0 1000 Z");
const peaks = (): Shape[] => [
  { geom: PEAK, x: 9.0, y: 2.0, w: 4.9 * 0.884, h: 5.5, tone: "full" },
  { geom: path(1000, 1000, "M 1000 0 L 1000 1000 L 0 1000 Z"), x: 11.35, y: 3.6, w: W - 11.35, h: H - 3.6, tone: "tint" },
  { geom: PEAK, x: 8.2, y: 4.7, w: 3.3, h: 2.8, tone: "deep" },
  { geom: PEAK, x: 10.35, y: 2.0, w: 1.63, h: 2.07, tone: "mark" },
];

const panel = (): Shape[] => [
  { geom: preset("rect"), x: 9.6, y: 0, w: W - 9.6, h: H, tone: "full" },
  { geom: preset("rect"), x: 9.6, y: 0, w: 0.16, h: H, tone: "mark" },
];

const DRAWN: Readonly<Record<Motif, () => Shape[]>> = {
  tiles,
  rings,
  hills,
  leaves,
  columns,
  dots,
  peaks,
  panel,
};

const slot = (name: string, mods = ""): string =>
  `<a:solidFill><a:schemeClr val="${name}">${mods}</a:schemeClr></a:solidFill>`;
/** A darker shade, or a paler tint, of less colour than the field it stands on. */
const shade = (mod: number, off = 0): string =>
  `<a:lumMod val="${mod}"/>${off === 0 ? "" : `<a:lumOff val="${off}"/><a:satMod val="60000"/>`}`;

/** Each tone's fill on the cover's field, dk2, and on a section slide's, accent1. */
const COVER: Readonly<Record<Tone, string>> = {
  full: slot("accent1"),
  tint: slot("accent1", shade(50_000, 50_000)),
  deep: slot("tx2", shade(75_000)),
  mark: slot("accent2"),
};
const SECTION: Readonly<Record<Tone, string>> = {
  full: slot("accent1", shade(75_000)),
  tint: slot("accent1", shade(60_000, 40_000)),
  deep: slot("tx2"),
  mark: slot("accent2"),
};

const emu = (v: number): number => Math.round(v * IN);

/** Where the tiles' square starts down the slide on the covers whose field is not the whole slide. */
const TILES_Y: Readonly<Partial<Record<CoverTreatment, number>>> = { split: 0.72, band: 1.2 };

/**
 * A graphic's shapes as its layout's own art, drawn on every slide of it: any motif on a cover or section slide that
 * is one field, and the tiles on the others.
 */
export function coverArt(cover: CoverTreatment, motif: Motif, section: boolean): string[] {
  const drawn = cover === "field" ? motif : "tiles";
  const down = (TILES_Y[cover] ?? 2.15) - 2.15;
  return motifArt(drawn, section, down);
}

export function motifArt(motif: Motif, section: boolean, down = 0): string[] {
  const fills = section ? SECTION : COVER;
  return DRAWN[motif]().map(
    (s, i) =>
      `<p:sp><p:nvSpPr><p:cNvPr id="${30 + i}" name="Cover ${motif} ${i + 1}"/><p:cNvSpPr/><p:nvPr userDrawn="1"/></p:nvSpPr>` +
      `<p:spPr><a:xfrm${s.attrs ?? ""}><a:off x="${emu(s.x)}" y="${emu(s.y + down)}"/><a:ext cx="${emu(s.w)}" cy="${emu(s.h)}"/></a:xfrm>${s.geom}` +
      `${fills[s.tone]}<a:ln><a:noFill/></a:ln></p:spPr></p:sp>`,
  );
}
