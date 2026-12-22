// The deck starter's cover and section slide, drawn in a theme's treatment, the cover with a graphic right of its
// words; and the title and text placeholders every layout of the starter is made of.
import {
  artXml,
  box,
  IN,
  inches,
  phXml,
  plain,
  SLIDE_W,
  TEXT_PROMPT,
  TITLE,
  TITLE_PROMPT,
  type StarterBox,
  type StarterPh,
} from "./pptx-master.ts";
import { coverArt, WORDS_END } from "./cover-art.ts";
import type { CoverTreatment, DeckThemeSpec } from "./pptx-themes.ts";

export interface StarterLayout {
  readonly name: string;
  readonly type: string;
  /** p:bg's fill slot, when the layout is not the master's white. */
  readonly background: string | null;
  /** The design's shapes, drawn behind the placeholders. */
  readonly art: readonly string[];
  readonly pieces: readonly StarterPh[];
}

export const titlePh = (
  b: StarterBox = TITLE,
  lst = "",
  ph = 'type="title"',
  anchor: "t" | "b" | "ctr" = "t",
): StarterPh => ({
  id: 2,
  name: "Title 1",
  ph,
  box: b,
  anchor,
  lst,
  text: TITLE_PROMPT,
});
export const textPh = (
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
        // Three lines of the title and no more, so that the line under a short title stays near it.
        title: inches(0.9, 2.15, WIDE, 1.9),
        anchor: "t",
        titleSlot: "bg1",
        sub: inches(0.9, 4.15, WIDE, 1.3),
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

const COVER_SIDES = 91_440;

export function coverLayout(t: DeckThemeSpec, section: boolean): StarterLayout {
  const dark = section ? (t.cover === "band" ? "tx2" : "accent1") : "tx2";
  const c0 = coverOf(t.cover, dark, section);
  const beside = (b: StarterBox): StarterBox => ({ ...b, w: WORDS_END - b.x });
  // A section slide draws the graphic where its field is the whole slide, which alone holds it apart from the words.
  const c =
    section && t.cover !== "field"
      ? c0
      : {
          ...c0,
          art: [...c0.art, ...coverArt(t.cover, t.motif, section)],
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
