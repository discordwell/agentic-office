// The deck starter's twelve layouts, drawn for one theme: the cover and the section slide in the theme's treatment
// (pptx-cover.ts), six content layouts whose titles share one top-anchored box and one mark, an agenda and a dark
// closing layout with the title down the left, and a cover and a content slide that carry a photo (pptx-photo.ts). The
// placeholders' places differ by theme only on the cover and the section slide, so every theme's layouts carry the same
// names (pml/names.ts): a short text below a content placeholder is its "takeaway", and the cover's short line above its
// title, in spaced capitals, is its "kicker".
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
  SLIDE_H,
  SLIDE_W,
  TITLE,
  TREE_HEAD,
  type RunLook,
  type StarterBox,
  type StarterPh,
} from "./pptx-master.ts";
import { contrast } from "../checks/sheet-look.ts";
import { coverLayout, textPh, titlePh, type StarterLayout } from "./pptx-cover.ts";
import { photoAside, photoCover } from "./pptx-photo.ts";
import type { DeckThemeSpec, TitleMark } from "./pptx-themes.ts";

/** What each layout is for, in the words a read prints after its name. */
export const USES: Readonly<Record<string, string>> = {
  "Title Slide":
    "the cover: a kicker line (the organisation and the occasion), the title, then who presents",
  "Title and Content": "one idea: bullets, a table, a chart or a row of cards",
  Agenda: "what the talk covers: a numbered line, or a card in a column, a part",
  "Section Header": "a divider that names the next part",
  "Two Content": "two things side by side: a comparison, or words beside a chart",
  "Content and Takeaway": "a table, a chart or cards, and under it what its title leaves out: a limit, a cost, what comes next",
  "Big Number": "one figure that makes the point, and what it means under it",
  "Title Only": "a title over shapes or a picture you place",
  Blank: "a picture or a diagram across the whole slide",
  Closing: "the last slide, dark: the ask or the decision, a numbered line or a card each",
  "Photo Cover": "the cover with a photo filling its right half: `picture: photo.jpg`, `alt:` under it",
  "Photo and Content": "a photo down the right side, and bullets or cards beside it",
};

/** One large figure and under it what it means, light on a dark block as wide as the content. */
const FIGURE_BLOCK: StarterBox = box(0.6, 1.85, FULL, 4.5);
const FIGURE = inches(1.0, 1.85, 11.3, 2.8);
const MEANING = inches(1.0, 4.68, 11.3, 1.35);

const HALF = (FULL - Math.round(0.4 * IN)) / 2;
const contentPh = (id: number, idx: number, b: StarterBox, ph = `idx="${idx}"`): StarterPh => ({
  id,
  name: `Content Placeholder ${id - 1}`,
  ph,
  box: b,
  text: BODY_PROMPT,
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

/** The title of a content layout, on the rule under it where the theme's mark is one. */
const titleOf = (t: DeckThemeSpec): StarterPh =>
  t.mark === "underline" ? titlePh(ON_RULE, "", 'type="title"', "b") : titlePh();

/** A content layout: the title, its pieces, the footers; the theme's mark behind them. A title on a rule sits on it. */
const content = (
  t: DeckThemeSpec,
  footer: string | null,
  name: string,
  type: string,
  pieces: readonly StarterPh[],
  art: readonly string[] = [],
): StarterLayout => ({
  name,
  type,
  background: null,
  art: [markArt(t), ...art],
  pieces: [
    titleOf(t),
    ...pieces,
    ...footerPhs(10, footer),
  ],
});

/**
 * Light text on a dark field: a title's and a content's levels take bg1. `first` and `size`: the first level's own
 * spacing and size.
 */
const light = (levels: number, mark = "", first = "", size = ""): string =>
  Array.from(
    { length: levels },
    (_, i) =>
      `<a:lvl${i + 1}pPr>${i === 0 ? first : ""}${mark}<a:defRPr${i === 0 ? size : ""}>${fill("bg1")}</a:defRPr></a:lvl${i + 1}pPr>`,
  ).join("");

/** WCAG 2's least contrast for large text, as the marks of 18 pt lines and more are. */
const MARK_SHOWS = 3;

/** What stands out on the dark field, where the master's accent1 is lost: accent2 where it shows there, else bg1. */
function onDark(t: DeckThemeSpec): string {
  const rgb = new Map(t.colors);
  const shows = contrast(rgb.get("accent2") ?? "", rgb.get("dk2") ?? "") >= MARK_SHOWS;
  return shows ? "accent2" : "bg1";
}

/**
 * The agenda and the closing slide: the title down the left and the content beside it, both about one middle line, so
 * that two lines or six stand as placed there. The agenda's title is on a dark column, the closing slide is all dark.
 */
const COLUMN = Math.round(4.6 * IN);
const BESIDE: StarterBox = { ...box(5.3, 0.9, SLIDE_W - Math.round(5.3 * IN) - SIDE, 5.65) };
const COLUMN_TITLE: StarterBox = inches(0.6, 1.25, 3.6, 4.95);
const COLUMN_RULE = inches(0.6, 1.0, 0.6, 0.06);
/** The levels of a list with room to itself: 24 pt lines well apart, the deeper ones as elsewhere. */
const APART = '<a:spcBef><a:spcPts val="2000"/></a:spcBef>';

const agenda = (t: DeckThemeSpec, footer: string | null): StarterLayout => ({
  name: "Agenda",
  type: "cust",
  background: null,
  art: [
    artXml(20, "Title Column", { x: 0, y: 0, w: COLUMN, h: SLIDE_H }, "tx2"),
    artXml(21, "Title Mark", COLUMN_RULE, "accent2"),
  ],
  pieces: [
    titlePh(COLUMN_TITLE, light(1)),
    { ...contentPh(3, 1, BESIDE), anchor: "ctr", lst: `<a:lvl1pPr>${APART}</a:lvl1pPr>` },
    ...footerPhs(10, footer).map((p) =>
      p.ph.includes('"ftr"') ? { ...p, box: { ...p.box, x: BESIDE.x, w: Math.round(3.5 * IN) } } : p,
    ),
  ],
});

const closing = (t: DeckThemeSpec, footer: string | null): StarterLayout => ({
  name: "Closing",
  type: "cust",
  background: "tx2",
  art: [artXml(20, "Title Mark", inches(4.7, 2.0, 0.05, 3.45), onDark(t))],
  pieces: [
    titlePh({ ...BESIDE, x: SIDE, w: COLUMN_TITLE.w }, light(1), 'type="title"', "ctr"),
    {
      ...contentPh(3, 1, BESIDE),
      anchor: "ctr",
      lst: light(9, markClr(onDark(t)), APART, ' sz="2800"'),
    },
    ...footerPhs(10, footer, "bg2"),
  ],
});

const takeaway = (at: StarterBox, look: RunLook): StarterPh =>
  textPh(4, 'type="body" sz="quarter" idx="2"', at, plain(look));

/** The twelve layouts, in the master's order. Their names are the ones deck.slides' `add` takes. */
export function layoutsOf(t: DeckThemeSpec, footer: string | null): StarterLayout[] {
  const right = { ...box(0.6, CONTENT_Y, HALF, CONTENT_H), x: SIDE + HALF + Math.round(0.4 * IN) };
  const figure = plain({ size: 11500, slot: onDark(t), font: "+mj", bold: true });
  return [
    coverLayout(t, false),
    content(t, footer, "Title and Content", "obj", [contentPh(3, 1, BODY)]),
    agenda(t, footer),
    coverLayout(t, true),
    content(t, footer, "Two Content", "twoObj", [
      contentPh(3, 1, box(0.6, CONTENT_Y, HALF, CONTENT_H), 'sz="half" idx="1"'),
      contentPh(4, 2, right, 'sz="half" idx="2"'),
    ]),
    content(t, footer, "Content and Takeaway", "objOverTx", [
      contentPh(3, 1, box(0.6, CONTENT_Y, FULL, 3.85)),
      {
        ...takeaway(box(0.6, 5.65, FULL, 0.95), {
          size: 2400,
          slot: "tx2",
          font: "+mn",
          bold: true,
        }),
        anchor: "ctr",
        band: "bg2",
      },
    ]),
    content(
      t,
      footer,
      "Big Number",
      "cust",
      [
        textPh(3, 'type="body" idx="1"', FIGURE, figure, "b"),
        takeaway(MEANING, { size: 2800, slot: "bg1", font: "+mn" }),
      ],
      [artXml(21, "Figure Block", FIGURE_BLOCK, "tx2")],
    ),
    content(t, footer, "Title Only", "titleOnly", []),
    { name: "Blank", type: "blank", background: null, art: [], pieces: [] },
    closing(t, footer),
    photoCover(t),
    photoAside(markArt(t), titleOf(t), footer),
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
