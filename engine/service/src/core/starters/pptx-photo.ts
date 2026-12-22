// The deck starter's two layouts that carry a photo to the slide's edges: a cover with its words on the dark field
// beside the photo, and a content slide with the photo down its right side. Each has a picture placeholder, which a
// picture fills by being cropped to it, and keeps every word and the slide's number clear of it.
import {
  artXml,
  BODY_PROMPT,
  footerPhs,
  IN,
  inches,
  plain,
  SIDE,
  SLIDE_H,
  SLIDE_W,
  TEXT_PROMPT,
  type StarterBox,
  type StarterPh,
} from "./pptx-master.ts";
import { textPh, titlePh, type StarterLayout } from "./pptx-cover.ts";
import type { DeckThemeSpec } from "./pptx-themes.ts";

/** The whole height of the slide from `x` inches to its right edge. */
const fromX = (x: number): StarterBox => ({ x: Math.round(x * IN), y: 0, w: SLIDE_W - Math.round(x * IN), h: SLIDE_H });

const photoPh = (id: number, b: StarterBox): StarterPh => ({
  id,
  name: `Picture Placeholder ${id - 1}`,
  ph: 'type="pic" idx="13"',
  box: b,
  lst: `<a:lvl1pPr marL="0" indent="0" algn="ctr"><a:buNone/><a:defRPr sz="1400"/></a:lvl1pPr>`,
  text: TEXT_PROMPT.replace("Click to edit Master text styles", "Click the icon to add a picture"),
});

/** The words' left edge and width on the cover, and where its photo starts, in inches. */
const [WORDS_X, WORDS_W, PHOTO_X] = [0.8, 4.95, 6.15];

export function photoCover(t: DeckThemeSpec): StarterLayout {
  const title = plain({ size: 3600, slot: "bg1", font: "+mj", bold: t.bold });
  const sub = plain({ size: 2400, slot: "bg2", font: "+mn", mark: "bg2" });
  const kicker = plain({ size: 1600, slot: "accent2", font: "+mn", bold: true, caps: true });
  const words: readonly StarterPh[] = [
    { ...textPh(4, 'type="body" sz="quarter" idx="2"', inches(WORDS_X, 0.75, WORDS_W, 0.7), kicker, "b"), name: "Kicker 3" },
    titlePh(inches(WORDS_X, 1.6, WORDS_W, 2.6), title, 'type="ctrTitle"', "b"),
    { ...textPh(3, 'type="subTitle" idx="1"', inches(WORDS_X, 4.65, WORDS_W, 1.7), sub), name: "Subtitle 2" },
  ];
  return {
    name: "Photo Cover",
    type: "title",
    background: "tx2",
    art: [artXml(20, "Cover Rule", inches(WORDS_X + 0.1, 4.4, 0.8, 0.08), "accent2")],
    pieces: [...words.map((p) => ({ ...p, sides: IN / 10 })), photoPh(5, fromX(PHOTO_X))],
  };
}

/** Where the photo of a content slide starts, and the width of the words beside it. */
const ASIDE = fromX(8.1);
const BESIDE = ASIDE.x - SIDE - Math.round(0.45 * IN);
/** The content's top and height: clear of a title of two lines, as one this narrow often is. */
const WORDS: StarterBox = { ...inches(0.6, 1.8, 0, 4.75), w: BESIDE };
/** A few short lines beside a photo stand well apart. */
const APART = '<a:lvl1pPr><a:spcBef><a:spcPts val="1800"/></a:spcBef></a:lvl1pPr>';

/** `mark`: the title's own mark on the theme's content slides, and `title` its place, which this one's is a part of. */
export function photoAside(mark: string, title: StarterPh, footer: string | null): StarterLayout {
  const narrow = (b: StarterBox): StarterBox => ({ ...b, w: BESIDE });
  // The slide number stands where the words end, and the date before it, neither on the photo.
  const [number, date] = [Math.round(0.8 * IN), Math.round(1.4 * IN)];
  const end = SIDE + BESIDE;
  const foot: Readonly<Record<string, Pick<StarterBox, "x" | "w">>> = {
    sldNum: { x: end - number, w: number },
    dt: { x: end - number - date, w: date },
    ftr: { x: SIDE, w: BESIDE - number - date },
  };
  return {
    name: "Photo and Content",
    type: "cust",
    background: null,
    art: [mark],
    pieces: [
      { ...title, box: narrow(title.box) },
      { id: 3, name: "Content Placeholder 2", ph: 'idx="1"', box: WORDS, lst: APART, text: BODY_PROMPT },
      photoPh(4, ASIDE),
      ...footerPhs(10, footer).map((p) => ({ ...p, box: { ...p.box, ...foot[/type="(\w+)"/u.exec(p.ph)?.[1] ?? ""] } })),
    ],
  };
}
