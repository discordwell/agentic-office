// What the deck generator writes: a deck described in a person's terms, with every place in EMU. The writer
// (write.ts) turns it into PresentationML; nothing here knows XML. Piece names are unique on their slide, so a
// declaration, a label and a task name a piece by its slide and its name.

export const EMU_PER_IN = 914_400;
export const inch = (v: number): number => Math.round(v * EMU_PER_IN);
/** 13.33 × 7.50 in, 16:9, as PowerPoint's default. */
export const SLIDE = { cx: 12_192_000, cy: 6_858_000 } as const;

export interface GBox {
  readonly x: number;
  readonly y: number;
  readonly w: number;
  readonly h: number;
}
export const box = (x: number, y: number, w: number, h: number): GBox => ({
  x: inch(x),
  y: inch(y),
  w: inch(w),
  h: inch(h),
});

/** A theme slot or mapped name as written (accent1, tx2), or a hex. */
export type GColor = { readonly slot: string } | { readonly rgb: string };
/** An external address, or a jump to a slide by its index from 0. */
export type GLink = { readonly url: string } | { readonly slide: number };

export interface GRun {
  readonly text: string;
  /** Points. */
  readonly size?: number;
  readonly bold?: boolean;
  readonly italic?: boolean;
  readonly color?: GColor;
  /** A face name or a theme reference such as +mj-lt. */
  readonly font?: string;
  readonly link?: GLink;
  /** A field: its cached text is `text`. */
  readonly field?: "slidenum";
}
export interface GPara {
  readonly runs: readonly GRun[];
  /** 1 to 9, as a person counts. */
  readonly level?: number;
  /** "none" writes a:buNone; a character writes a:buChar. */
  readonly bullet?: "none" | { readonly char: string };
  readonly align?: "l" | "ctr" | "r";
}
export interface GBody {
  readonly paras: readonly GPara[];
  readonly autofit?: "none" | "shrink" | "grow";
  /** A shrink body's stored scale, percent. */
  readonly fontScale?: number;
  readonly anchor?: "t" | "ctr" | "b";
  readonly wrap?: "none";
}

export type PhType =
  | "title"
  | "ctrTitle"
  | "subTitle"
  | "body"
  | "obj"
  | "pic"
  | "chart"
  | "tbl"
  /** A slide's own date, footer and slide-number placeholders, at the layout's idx 10, 11 and 12. */
  | "dt"
  | "ftr"
  | "sldNum";
export interface GPh {
  readonly type: PhType;
  readonly idx: number;
}

interface Named {
  readonly name: string;
  readonly alt?: string;
  readonly hidden?: boolean;
}
export type GPiece =
  | (Named & {
      readonly kind: "shape";
      /** A placeholder takes its layout's place when it has no box. */
      readonly ph?: GPh;
      readonly box?: GBox;
      readonly body?: GBody;
      /** A text box (txBox) when true; otherwise a shape of `geom`. */
      readonly textBox?: boolean;
      readonly geom?: string;
      readonly fill?: GColor;
      readonly line?: GColor;
    })
  | (Named & {
      readonly kind: "picture";
      readonly ph?: GPh;
      readonly box: GBox;
      /** Index into GDeck.media. */
      readonly media: number;
    })
  | (Named & {
      readonly kind: "table";
      readonly ph?: GPh;
      readonly box: GBox;
      /** Row 1 is the header row. */
      readonly rows: readonly (readonly string[])[];
    })
  | (Named & {
      readonly kind: "chart";
      readonly ph?: GPh;
      readonly box: GBox;
      /** Index into GDeck.charts. */
      readonly chart: number;
    })
  | (Named & {
      readonly kind: "group";
      readonly box: GBox;
      /** The members' coordinate space; the group's box when absent. */
      readonly child?: GBox;
      readonly flipH?: boolean;
      readonly flipV?: boolean;
      /** Degrees. */
      readonly rot?: number;
      readonly children: readonly GPiece[];
    })
  | (Named & {
      readonly kind: "connector";
      readonly box: GBox;
      /** Piece names on the same slide; an end that names none is loose. */
      readonly from?: string;
      readonly to?: string;
      /** The connection sites its ends are glued at, by index: 3 and 1, a rectangle's right and left, when absent. */
      readonly sites?: readonly [number, number];
      /** A preset of ECMA-376's connectors, straightConnector1 when absent, with its adjusts, adj1 first. */
      readonly geom?: string;
      readonly adjusts?: readonly number[];
      readonly rot?: 0 | 90 | 180 | 270;
      readonly flipH?: boolean;
      readonly flipV?: boolean;
      /** a:ln, whole; 1.5 pt in accent 1 with an arrowhead at its end when absent. */
      readonly look?: string;
    });

/** An entrance effect on a piece: on the whole piece, or one click per paragraph with a paragraph build. With
 * `withPrevious`, a whole-piece effect starts with the click before it, in that click's group. */
export interface GAnim {
  readonly piece: string;
  readonly by: "piece" | "paragraph";
  readonly withPrevious?: boolean;
}

export type LayoutName =
  | "Title Slide"
  | "Title and Content"
  | "Section Header"
  | "Two Content"
  | "Title Only"
  | "Blank";

export interface GSlide {
  readonly layout: LayoutName;
  readonly pieces: readonly GPiece[];
  /** The notes body's paragraphs; no notes slide when absent. */
  readonly notes?: readonly string[];
  readonly hidden?: boolean;
  readonly transition?: "fade" | "push";
  /** A slide colour map that swaps text and background, light text on a dark slide (p:clrMapOvr). */
  readonly darkColorMap?: boolean;
  readonly animate?: readonly GAnim[];
}

export interface GTheme {
  readonly name: string;
  /** RRGGBB by slot: dk1 lt1 dk2 lt2 accent1-6 hlink folHlink. */
  readonly colors: Readonly<Record<string, string>>;
  readonly major: string;
  readonly minor: string;
}

export interface GChart {
  readonly title: string;
  readonly categories: readonly string[];
  readonly series: readonly { readonly name: string; readonly values: readonly number[] }[];
}
/** A PNG drawn from its colours: `w` by `h` pixels in vertical bands, with a centred disc when `disc` names one, so a
 * picture drawn at another aspect shows it. */
export interface GMedia {
  readonly w: number;
  readonly h: number;
  readonly bands: readonly string[];
  readonly disc?: string;
}

export interface GDeck {
  readonly title: string;
  readonly theme: GTheme;
  /** The Section Header layout's title declares its own size, in points. */
  readonly sectionTitleSize: number;
  readonly slides: readonly GSlide[];
  /** Slide indexes from 0 per section. */
  readonly sections?: readonly { readonly name: string; readonly slides: readonly number[] }[];
  readonly customShows?: readonly { readonly name: string; readonly slides: readonly number[] }[];
  readonly charts: readonly GChart[];
  readonly media: readonly GMedia[];
  /** The master's date and footer at 12 pt and its number a slide-number field, as PowerPoint writes a master; plain
   * ones when absent, so a deck that leaves it out keeps its bytes. */
  readonly footerStyles?: boolean;
}
