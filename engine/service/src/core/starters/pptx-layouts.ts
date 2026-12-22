// The deck starter's nine layouts, drawn for one theme: the cover and the section slide in the theme's treatment, the
// cover with a graphic right of its words, six content layouts whose titles share one top-anchored box and one mark,
// and a dark closing layout whose content area takes pieces (ours on a white one). The placeholders' places differ by
// theme only on the cover and the section slide, so every theme's layouts carry the same names (pml/names.ts): a short
// text below a content placeholder is its "takeaway", and the cover's short line above its title, in spaced capitals,
// is its "kicker".
// USES says what each layout is for, and a read of a deck whose theme is a starter's prints it.
import {
  artXml,
  BODY,
  fill,
  BODY_PROMPT,
  box,
  CONTENT_H,
  CONTENT_Y,
  footerPhs,
  FULL,
  IN,
  inches,
  markClr,
  phXml,
  plain,
  PML_NS,
  SIDE,
  SLIDE_W,
  TEXT_PROMPT,
  TITLE,
  tileXml,
  TITLE_PROMPT,
  TREE_HEAD,
  type RunLook,
  type StarterBox,
  type StarterPh,
} from "./pptx-master.ts";
import { contrast } from "../checks/sheet-look.ts";
import type { CoverTreatment, DeckThemeSpec, TitleMark } from "./pptx-themes.ts";

export interface StarterLayout {
  readonly name: string;
  readonly type: string;
  /** p:bg's fill slot, when the layout is not the master's white. */
  readonly background: string | null;
  /** The design's shapes, drawn behind the placeholders. */
  readonly art: readonly string[];
  readonly pieces: readonly StarterPh[];
}

/** What each layout is for, in the words a read prints after its name. */
export const USES: Readonly<Record<string, string>> = {
  "Title Slide":
    "the cover: a kicker line (the organisation and the occasion), the title, then who presents",
  "Title and Content": "one idea: bullets, a table, a chart or a row of cards",
  "Section Header": "a divider that names the next part",
  "Two Content": "two things side by side: a comparison, or words beside a chart",
  "Content and Takeaway": "a table, a chart or cards, with the one line to remember under it",
  "Big Number": "one figure that makes the point, and what it means under it",
  "Title Only": "a title over shapes or a picture you place",
  Blank: "a picture or a diagram across the whole slide",
  Closing: "the last slide, dark: the ask or the decision, its pieces in the content area",
};

const HALF = (FULL - Math.round(0.4 * IN)) / 2;
const titlePh = (
  b: StarterBox = TITLE,
  lst = "",
  ph = 'type="title"',
  anchor: "t" | "b" = "t",
): StarterPh => ({
  id: 2,
  name: "Title 1",
  ph,
  box: b,
  anchor,
  lst,
  text: TITLE_PROMPT,
});
const contentPh = (id: number, idx: number, b: StarterBox, ph = `idx="${idx}"`): StarterPh => ({
  id,
  name: `Content Placeholder ${id - 1}`,
  ph,
  box: b,
  text: BODY_PROMPT,
});
const textPh = (
  id: number,
  ph: string,
  b: StarterBox,
  lst: string,
  anchor?: "t" | "b",
): StarterPh => ({
  id,
  name: `Text Placeholder ${id - 1}`,
  ph,
  box: b,
  ...(anchor === undefined ? {} : { anchor }),
  lst,
  text: TEXT_PROMPT,
});

/** The short rule over a title, and the title that stands on a rule as wide as the slide's content. */
const RULE = inches(0.6, 0.36, 0.6, 0.06);
const ON_RULE: StarterBox = { ...TITLE, y: Math.round(0.3 * IN) };

/** The mark beside every content slide's title. */
function markArt(t: DeckThemeSpec): string {
  const shapes: Readonly<Record<TitleMark, readonly [StarterBox, string]>> = {
    rule: [RULE, "accent2"],
    topbar: [box(0, 0, SLIDE_W, 0.12), "tx2"],
    sidebar: [inches(0.4, 0.58, 0.07, 0.48), "accent1"],
    underline: [box(0.6, 1.45, FULL, 0.02), "accent1"],
  };
  const [b, slot] = shapes[t.mark];
  return artXml(20, "Title Mark", b, slot);
}

/**
 * A cover's or a section slide's places: its background, its shapes, the title's and the subtitle's boxes and
 * colours, and the cover's kicker line above its title. A cover's title is top-anchored under its kicker, so the two
 * stay together whatever the title's length; a section slide keeps its title on the band's or field's edge.
 */
interface Cover {
  readonly background: string | null;
  readonly art: readonly string[];
  readonly title: StarterBox;
  readonly anchor: "t" | "b";
  readonly titleSlot: string;
  readonly sub: StarterBox;
  readonly subSlot: string;
  readonly kicker: StarterBox;
  readonly kickerSlot: string;
}

const WIDE = 11.5;

/** `dark` is the field's colour: dk2 on the cover, accent1 on a section slide. */
function coverOf(treatment: CoverTreatment, dark: string, section: boolean): Cover {
  switch (treatment) {
    case "field":
      return {
        background: dark,
        art: [artXml(20, "Cover Rule", inches(1.0, 1.95, 0.8, 0.08), "accent2")],
        title: inches(0.9, 2.15, WIDE, 2.45),
        anchor: "t",
        titleSlot: "bg1",
        sub: inches(0.9, 4.8, WIDE, 1.3),
        subSlot: "bg2",
        kicker: inches(0.9, 1.4, WIDE, 0.45),
        kickerSlot: "accent2",
      };
    case "split":
      return {
        background: null,
        art: [
          artXml(20, "Cover Field", box(0, 0, SLIDE_W, 4.65), dark),
          artXml(21, "Cover Strip", box(0, 4.65, SLIDE_W, 0.1), "accent2"),
        ],
        title: section ? inches(0.9, 1.2, WIDE, 3.1) : inches(0.9, 1.5, WIDE, 2.9),
        anchor: section ? "b" : "t",
        titleSlot: "bg1",
        sub: inches(0.9, 5.05, WIDE, 1.4),
        subSlot: "tx2",
        kicker: inches(0.9, 0.95, WIDE, 0.45),
        kickerSlot: "accent2",
      };
    case "band":
      return {
        background: null,
        art: [artXml(20, "Cover Band", box(0, 5.1, SLIDE_W, 2.4), dark)],
        title: section ? inches(0.9, 1.4, WIDE, 3.4) : inches(0.9, 1.6, WIDE, 3.2),
        anchor: section ? "b" : "t",
        titleSlot: "tx2",
        sub: inches(0.9, 5.45, WIDE, 1.5),
        subSlot: "bg1",
        kicker: inches(0.9, 1.05, WIDE, 0.45),
        kickerSlot: "accent1",
      };
    case "plain":
      return {
        background: null,
        art: [artXml(20, "Cover Rule", inches(0.9, 2.05, 0.1, 3.5), "accent1")],
        title: inches(1.2, 2.0, 10.9, 2.3),
        anchor: "t",
        titleSlot: "tx2",
        sub: inches(1.2, 4.4, 10.9, 1.2),
        subSlot: "accent1",
        kicker: inches(1.2, 1.45, 10.9, 0.45),
        kickerSlot: "accent2",
      };
  }
}

/** Where a cover's graphic goes: a square right of its words, on the treatment's dark field or on white. */
const GRAPHIC: Readonly<Record<CoverTreatment, StarterBox>> = {
  field: inches(9.23, 2.15, 3.2, 3.2),
  split: inches(9.23, 0.72, 3.2, 3.2),
  band: inches(9.23, 1.2, 3.2, 3.2),
  plain: inches(9.23, 2.15, 3.2, 3.2),
};
/**
 * The graphic's tiles, row by row: none, accent1, its tint, and one in accent2, the colour a deck's pieces mark what
 * to notice in, as a deck's cards and its one marked piece.
 */
const TILES = [
  [null, "tint", "full"],
  ["tint", "full", "tint"],
  ["full", "tint", "mark"],
] as const;
const TINT = '<a:lumMod val="50000"/><a:lumOff val="50000"/>';

/** The cover's graphic: three rows of three tiles filling `g`, 0.18 in apart. */
function graphicArt(g: StarterBox): string[] {
  const gap = Math.round(0.18 * IN);
  const side = Math.round((g.w - 2 * gap) / 3);
  return TILES.flatMap((row, r) =>
    row.flatMap((fill, c) => {
      if (fill === null) return [];
      const b = { x: g.x + c * (side + gap), y: g.y + r * (side + gap), w: side, h: side };
      const id = 30 + r * 3 + c;
      return [
        fill === "mark"
          ? tileXml(id, b, "accent2")
          : tileXml(id, b, "accent1", fill === "tint" ? TINT : ""),
      ];
    }),
  );
}

const COVER_SIDES = 91_440;

function coverLayout(t: DeckThemeSpec, section: boolean): StarterLayout {
  const dark = section ? (t.cover === "band" ? "tx2" : "accent1") : "tx2";
  const c0 = coverOf(t.cover, dark, section);
  // A cover's words end 0.45 in left of its graphic.
  const g = GRAPHIC[t.cover];
  const beside = (b: StarterBox): StarterBox => ({ ...b, w: g.x - Math.round(0.45 * IN) - b.x });
  const c = section
    ? c0
    : {
        ...c0,
        art: [...c0.art, ...graphicArt(g)],
        title: beside(c0.title),
        sub: beside(c0.sub),
        kicker: beside(c0.kicker),
      };
  // 40 pt: a title of about seven words keeps to two lines beside the cover's graphic.
  const size = 4000;
  const title = plain({ size, slot: c.titleSlot, font: "+mj", bold: t.bold });
  const sub = plain({ size: 2000, slot: c.subSlot, font: "+mn", mark: c.subSlot });
  const kicker = plain({
    size: 1400,
    slot: c.kickerSlot,
    font: "+mn",
    bold: true,
    caps: true,
  });
  const pieces: readonly StarterPh[] = section
    ? [
        titlePh(c.title, title, 'type="title"', c.anchor),
        textPh(3, 'type="body" idx="1"', c.sub, sub),
      ]
    : [
        {
          ...textPh(4, 'type="body" sz="quarter" idx="2"', c.kicker, kicker, "b"),
          name: "Kicker 3",
        },
        titlePh(c.title, title, 'type="ctrTitle"', c.anchor),
        { ...textPh(3, 'type="subTitle" idx="1"', c.sub, sub), name: "Subtitle 2" },
      ];
  return {
    name: section ? "Section Header" : "Title Slide",
    type: section ? "secHead" : "title",
    background: c.background,
    art: c.art,
    // Beside the treatment's rule or in its field, not on the content slides' edge: the master's insets are not theirs.
    pieces: pieces.map((p) => ({ ...p, sides: COVER_SIDES })),
  };
}

/** A content layout: the title, its pieces, the footers; the theme's mark behind them. A title on a rule sits on it. */
const content = (
  t: DeckThemeSpec,
  footer: string | null,
  name: string,
  type: string,
  pieces: readonly StarterPh[],
): StarterLayout => ({
  name,
  type,
  background: null,
  art: [markArt(t)],
  pieces: [
    t.mark === "underline" ? titlePh(ON_RULE, "", 'type="title"', "b") : titlePh(),
    ...pieces,
    ...footerPhs(10, footer),
  ],
});

/** Light text on the closing layout's dark field: its title and content levels take bg1, its footers bg2. */
const light = (levels: number, mark = ""): string =>
  Array.from(
    { length: levels },
    (_, i) => `<a:lvl${i + 1}pPr>${mark}<a:defRPr>${fill("bg1")}</a:defRPr></a:lvl${i + 1}pPr>`,
  ).join("");

/** WCAG 2's least contrast for large text, as the marks of 18 pt lines and more are. */
const MARK_SHOWS = 3;

/** The list marks' colour on the dark field, where the master's accent1 is lost: accent2 where it shows, else bg1. */
function darkMark(t: DeckThemeSpec): string {
  const rgb = new Map(t.colors);
  const shows = contrast(rgb.get("accent2") ?? "", rgb.get("dk2") ?? "") >= MARK_SHOWS;
  return markClr(shows ? "accent2" : "bg1");
}

/** The closing layout: the title and the content area of a content slide on the dark colour, a rule above the title. */
const closing = (t: DeckThemeSpec, footer: string | null): StarterLayout => ({
  name: "Closing",
  type: "cust",
  background: "tx2",
  art: [artXml(20, "Title Mark", RULE, "accent2")],
  pieces: [
    titlePh(TITLE, light(1)),
    { ...contentPh(3, 1, BODY), lst: light(9, darkMark(t)) },
    ...footerPhs(10, footer, "bg2"),
  ],
});

const takeaway = (at: StarterBox, look: RunLook): StarterPh =>
  textPh(4, 'type="body" sz="quarter" idx="2"', at, plain(look));

/** The nine layouts, in the master's order. Their names are the ones deck.slides' `add` takes. */
export function layoutsOf(t: DeckThemeSpec, footer: string | null): StarterLayout[] {
  const right = { ...box(0.6, CONTENT_Y, HALF, CONTENT_H), x: SIDE + HALF + Math.round(0.4 * IN) };
  const figure = plain({ size: 8800, slot: "accent1", font: "+mj", bold: true });
  return [
    coverLayout(t, false),
    content(t, footer, "Title and Content", "obj", [contentPh(3, 1, BODY)]),
    coverLayout(t, true),
    content(t, footer, "Two Content", "twoObj", [
      contentPh(3, 1, box(0.6, CONTENT_Y, HALF, CONTENT_H), 'sz="half" idx="1"'),
      contentPh(4, 2, right, 'sz="half" idx="2"'),
    ]),
    content(t, footer, "Content and Takeaway", "objOverTx", [
      contentPh(3, 1, box(0.6, CONTENT_Y, FULL, 3.85)),
      {
        ...takeaway(box(0.6, 5.7, FULL, 0.85), {
          size: 2000,
          slot: "tx2",
          font: "+mn",
          bold: true,
        }),
        anchor: "ctr",
        band: "bg2",
      },
    ]),
    content(t, footer, "Big Number", "cust", [
      textPh(3, 'type="body" idx="1"', box(0.6, 1.8, FULL, 2.4), figure, "b"),
      takeaway(box(0.6, 4.3, FULL, 1.1), { size: 2400, slot: "tx1", font: "+mn" }),
    ]),
    content(t, footer, "Title Only", "titleOnly", []),
    { name: "Blank", type: "blank", background: null, art: [], pieces: [] },
    closing(t, footer),
  ];
}

const bgXml = (slot: string): string =>
  `<p:bg><p:bgPr><a:solidFill><a:schemeClr val="${slot}"/></a:solidFill><a:effectLst/></p:bgPr></p:bg>`;

export function layoutXml(l: StarterLayout): string {
  const bg = l.background === null ? "" : bgXml(l.background);
  return (
    `<p:sldLayout ${PML_NS} type="${l.type}" preserve="1"><p:cSld name="${l.name}">${bg}<p:spTree>` +
    `${TREE_HEAD}${l.art.join("")}${l.pieces.map(phXml).join("")}</p:spTree></p:cSld>` +
    "<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sldLayout>"
  );
}
