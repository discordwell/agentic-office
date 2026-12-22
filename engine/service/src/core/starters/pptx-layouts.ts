// The deck starter's nine layouts, drawn for one theme: the cover and the section slide in the theme's treatment
// (pptx-cover.ts), six content layouts whose titles share one top-anchored box and one mark,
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
  TITLE,
  TREE_HEAD,
  type RunLook,
  type StarterBox,
  type StarterPh,
} from "./pptx-master.ts";
import { contrast } from "../checks/sheet-look.ts";
import { coverLayout, textPh, titlePh, type StarterLayout } from "./pptx-cover.ts";
import type { DeckThemeSpec, TitleMark } from "./pptx-themes.ts";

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
