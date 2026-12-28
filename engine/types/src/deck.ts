// Deck units, coordinates and operations, beside DocOp and SheetOp so a caller in another feature reaches them
// without a ring. Every type a DeckOp names lives here or in this package's other files; the contracts re-export
// ThemeSlot, MappedSlot and ColorRef. The schemas are in contracts/src/deck/ops.ts.
import type { Brand } from "@agentic-office/ids";
import type { AnchorId, FileId } from "./ids.ts";
import type {
  ChartFill,
  DeckChartSeriesAgain,
  DeckChartSeriesIn,
  NamedPlace,
  NewChartKind,
  PieceSlots,
  ShapeRow,
  ShapeWords,
} from "./deck-compose.ts";
import type { ChartLookOp, SetFile, SetFooters } from "./deck-access.ts";
import type { AddMasterPicture, EditMasterPiece, SetDrawnPicture, SetDrawnWords } from "./deck-masters.ts";
import type { NewTable, TableOp } from "./deck-table.ts";
import type { FormatRuns } from "./ops.ts";
import type { ChartStack } from "./sheet.ts";

/** 914,400 per inch, 12,700 per point: the file's own unit. */
export type Emu = Brand<number, "Emu">;
export const EMU_PER_INCH = 914_400;
/** The wire and view unit, to two decimals. */
export const inches = (e: Emu): number => Math.round((e / EMU_PER_INCH) * 100) / 100;
export const emu = (inchesValue: number): Emu => Math.round(inchesValue * EMU_PER_INCH) as Emu;
/** A computed length as the file and ao's state hold it: whole, as EmuSchema reads no other. */
export const wholeEmu = (n: number): Emu => Math.round(n) as Emu;
/** Slide space, top left origin, after every group transform. */
export interface Box {
  readonly x: Emu;
  readonly y: Emu;
  readonly w: Emu;
  readonly h: Emu;
}
/** <p:sldId id> in ppt/presentation.xml: 256 to 2,147,483,647. Core-internal; the wire uses anchors. */
export type SlideKey = Brand<number, "SlideKey">;
/** "title", "cover.title", "body.1", "title@Section Header", "callout". */
export type ClassId = Brand<string, "ClassId">;
export type ThemeSlot =
  | "dk1"
  | "dk2"
  | "lt1"
  | "lt2"
  | "hlink"
  | "folHlink"
  | "accent1"
  | "accent2"
  | "accent3"
  | "accent4"
  | "accent5"
  | "accent6";
/** Resolved per slide through the colour map. */
export type MappedSlot = "tx1" | "bg1" | "tx2" | "bg2";
/** A colour as the file names it: dml-main.xsd ST_SchemeColorVal. */
export type ColorRef = ThemeSlot | MappedSlot;

export type DeckOp =
  | ReplaceWords
  | InsertParagraphs
  | DeleteUnits
  | DeckFormatRuns
  | BulletsOp
  | TableOp
  | AddShapes
  | AddPicture
  | AddDrawing
  | PlaceOp
  | ConnectOp
  | PictureOp
  | StyleOp
  | DeckChartOp
  | SlideOp;
/** One paragraph of a new shape's text, with the look it asks for; null: the shape's. */
export interface ShapeParagraph extends ShapeWords {
  readonly sizePt: number | null;
  readonly bold: boolean | null;
  /** A theme colour by name, as resolved at parse. */
  readonly color: string | null;
}
export type ShapeGeometry = "rect" | "roundRect" | "ellipse" | "chevron" | "line" | "arrow";
export interface NewShape {
  readonly geometry: ShapeGeometry;
  /** A preset by its own name, as `diamond`, in place of `geometry`: its colours may be six hex digits too. */
  readonly preset?: string;
  readonly paragraphs: readonly ShapeParagraph[];
  /** A theme colour by name or "none"; null: the default for its geometry. */
  readonly fill: string | null;
  readonly line: string | null;
  readonly color: string | null;
  readonly sizePt: number | null;
  readonly bold: boolean | null;
  readonly align: "left" | "center" | "right" | null;
  /** Its own place; null: the arrangement's. */
  readonly box: Box | null;
  /** A composed piece's named parts; null: a plain shape. */
  readonly slots: PieceSlots | null;
}
/** Shapes with text on a slide, laid out by an arrangement or each at its own box. */
export interface AddShapes {
  readonly op: "add_shapes";
  /** A slide, or an empty content placeholder of one, whose area they take. */
  readonly anchor: AnchorId;
  readonly shapes: readonly NewShape[];
  readonly arrange: "row" | "column" | "grid" | "timeline" | null;
  readonly columns: number | null;
  /** The area they are laid out in; null: the placeholder's or the slide's content area. */
  readonly area: Box | null;
  readonly gap: Emu | null;
  /** Each shape's height in a row, column or grid; null: a card as tall as its text needs, others the area's share. */
  readonly height: Emu | null;
  /** A group's name; a timeline is always grouped. */
  readonly group: string | null;
  /** A composed slide's rows over `shapes` in order; null: `arrange` lays the shapes out. */
  readonly rows: readonly ShapeRow[] | null;
}
export interface ReplaceWords {
  readonly op: "replace_words";
  /** null, with or without `slide`: only where the arm's targets are "anchor_or_text". */
  readonly anchor: AnchorId | null;
  /** A slide number as it was in draft base. */
  readonly slide?: number;
  readonly expect: string;
  readonly replace: string;
  readonly occurrence?: number;
  readonly exact?: boolean;
  /** With a chart's anchor: which of its texts, "title" or "series 2 name" (core/charts texts.ts), whose words `expect` are among. */
  readonly place?: string;
}
/** level 1 to 9, as a person counts. */
export interface NewParagraph {
  readonly text: string;
  readonly level?: number;
  readonly like?: AnchorId;
  /**
   * "•": a bullet, its level's own, or this one with its words hung off it where the level draws none. "none": no bullet
   * where its level draws one, its first line where the bullet stood. The number its list starts with,
   * "1.", "1)", "a." or "a)": numbered from there where its level draws a bullet, the number typed before its words off
   * them; elsewhere the paragraph and that number stay its words.
   */
  readonly bullet?: string;
  /** With where "all": the cell's paragraph of this number, from 1, stays here as it is, `text` its words. */
  readonly keep?: number;
}
/** What a new text box is given next: a fill, an outline alone, or its words' place in its height. */
export const BOX_FRAMES = ["filled", "outlined", "tall"] as const;
export type BoxFrame = (typeof BOX_FRAMES)[number];
export interface InsertParagraphs {
  readonly op: "insert_paragraphs";
  /** A paragraph, a box, notes, or a slide when `box` is given. */
  readonly anchor: AnchorId;
  /** "all": a table cell's paragraphs become these, those `keep` names as they are and the cell's others gone. */
  readonly where: "before" | "after" | "start" | "end" | "all";
  readonly paragraphs: readonly NewParagraph[];
  /** A new text box. */
  readonly box?: {
    readonly x: Emu;
    readonly y: Emu;
    readonly w: Emu | null;
    readonly h: Emu | null;
    readonly like: AnchorId | null;
    /** The size in points its words are set to after it is made, whose words in the deck it then looks like. */
    readonly wordsPt: number | null;
    /**
     * It keeps its height, for what it is given next: a fill or an outline, from whose edge its words stand in, or its
     * words' place in that height.
     */
    readonly framed?: BoxFrame;
    /** It is added though the slide has an empty placeholder its words could go in. */
    readonly beside?: boolean;
  };
}
/** Paragraphs, bullet groups or pieces. */
export interface DeleteUnits {
  readonly op: "delete_units";
  /** `alone`: a bullet without its sub-bullets, which stay where they are. */
  readonly targets: readonly { readonly anchor: AnchorId; readonly expect: string; readonly alone?: boolean }[];
}
/** doc.format's action "run" on a deck paragraph, cell or one-paragraph piece. expect absent: the whole paragraph. */
export interface DeckFormatRuns extends Omit<FormatRuns, "op" | "characterStyle" | "clear" | "fonts"> {
  readonly op: "deck_format_runs";
  /** A ColorRef, or six hex digits. */
  readonly color?: string;
  readonly departure: boolean;
}
export type BulletsOp =
  | {
      readonly op: "set_level";
      readonly items: readonly {
        readonly anchor: AnchorId;
        readonly expect: string;
        readonly level: number;
        readonly alone: boolean;
      }[];
    }
  | {
      readonly op: "move_bullets";
      /** A box or group anchor means all its bullets. */
      readonly items: readonly { readonly anchor: AnchorId; readonly expect: string }[];
      /** Each bullet without its sub-bullets, which stay where they are. */
      readonly alone?: boolean;
      readonly where: "before" | "after" | "into";
      readonly to: AnchorId;
    };
/** Applied in the order of its fields: move, size, align, distribute, order. */
export interface PlaceOp {
  readonly op: "place";
  readonly targets: readonly { readonly anchor: AnchorId; readonly expect: string }[];
  readonly member: boolean;
  /** x, y: the targets' bounding box's top left. */
  readonly move?:
    | { readonly dx: Emu; readonly dy: Emu }
    | { readonly x: Emu | null; readonly y: Emu | null };
  readonly size?: { readonly w: Emu | null; readonly h: Emu | null; readonly keepAspect: boolean };
  readonly align?: {
    readonly edge: "left" | "center" | "right" | "top" | "middle" | "bottom";
    readonly to: "selection" | "slide";
  };
  readonly distribute?: "horizontal" | "vertical";
  readonly order?: "front" | "back" | "forward" | "backward" | "listed";
  /**
   * Alone: the targets are a row of one size at equal steps; a copy of its last piece follows it per text, and the
   * row and every piece inside its span is scaled along its line so the row keeps its span. A text of several
   * paragraphs is a list of them. `after`: for each text the target it is a copy of and stands right after, the rest
   * of the row a step on. `beside`: the words of the pieces another row at the row's step gains with it, a number or a
   * heading for each of its pieces, each right after the piece `after` names. `fit`: where the row's words no longer fit, all of them are made smaller together until they
   * do, or the op is refused.
   */
  readonly row?: {
    readonly add: readonly (string | readonly string[])[];
    readonly after?: readonly AnchorId[];
    readonly beside?: readonly {
      readonly after: readonly AnchorId[];
      readonly add: readonly (string | readonly string[])[];
    }[];
    readonly fit?: boolean;
  };
  /**
   * Alone, one target: its copy at this box on the slide, in its group, holding `text` (null: its own), drawn right in
   * front of the piece `over` beside it (absent: of the target). A text of several paragraphs is a list of them.
   * `grow`: the group's box grows to hold a copy past it, its members where they are. `on`: a slide, this one or
   * another, at whose top level the copy goes, whole, a group with its members and a table with its cells, in front of
   * its pieces or of the one `over` names there.
   */
  readonly copy?: Box & {
    readonly text: string | readonly string[] | null;
    readonly over?: AnchorId;
    readonly grow?: boolean;
    readonly on?: AnchorId;
    /** The copy is this preset shape, in the copied one's look: `diamond`, by its name in the file. */
    readonly preset?: string;
  };
}
/** The side of a piece a connector leaves or meets, or its corner. */
export type ConnectSide =
  | "top"
  | "right"
  | "bottom"
  | "left"
  | "top left"
  | "top right"
  | "bottom left"
  | "bottom right";
/** An end of a connector: the piece it is glued to, by the side it gives, or with null the one a person would choose. */
export interface ConnectEnd {
  readonly anchor: AnchorId;
  readonly side: ConnectSide | null;
}
/** A place on a slide, from its top left. */
export interface SlidePoint {
  readonly x: Emu;
  readonly y: Emu;
}
/**
 * A new connector between two pieces of a slide in the look of the slide's others, or one that stands, `connector`, led
 * to others or drawn otherwise: what is null stays, or is as the others are.
 */
export interface ConnectOp {
  readonly op: "connect";
  readonly slide: AnchorId;
  readonly connector: { readonly anchor: AnchorId; readonly expect: string } | null;
  /** In the way its arrowhead points; null only for one that stands, whose end stays. */
  readonly from: ConnectEnd | null;
  readonly to: ConnectEnd | null;
  /** The ends of one that joins nothing, a new one's or a standing one's, in the way its arrowhead points. */
  readonly points?: { readonly from: SlidePoint; readonly to: SlidePoint };
  readonly run: "straight" | "elbow" | "curved" | null;
  /** Its arrowheads, where it comes from and where it goes. */
  readonly heads: { readonly from: boolean; readonly to: boolean } | null;
  /** Theme colour or RRGGBB. */
  readonly color: string | null;
  readonly widthPt: number | null;
  readonly dash: "solid" | "dash" | "dot" | null;
  /** The words beside a new one: "Yes". */
  readonly text: string | null;
}
/** What is cut off an image at each side, in thousandths of a percent of it (a:srcRect); below nought, room past it. */
export interface ImageCrop {
  readonly l: number;
  readonly t: number;
  readonly r: number;
  readonly b: number;
}
/** image null: alt text only. */
export interface PictureOp {
  readonly op: "replace_picture";
  readonly targets: readonly {
    readonly anchor: AnchorId;
    readonly expect: string;
    readonly image: FileId | null;
    /** With no image: the picture of the deck whose image it takes, as that stood before the save. */
    readonly from?: AnchorId;
    /** Its name in the file, which its line shows; absent keeps it. */
    readonly name?: string;
    readonly fit: "fill" | "fit";
    /** "keep" keeps the old alt text. */
    readonly alt: string;
    /** The alt text's title (p:cNvPr title), "" to take it out; absent keeps it. */
    readonly altTitle?: string;
    /** With no image: where a click on the piece leads, a whole address or a target the deck shows; "" takes it off. */
    readonly link?: string;
    /** With no image: the picture it holds drawn again at its own aspect, whole in its frame or cropped to fill it. */
    readonly aspect?: "fit" | "fill";
    /** What of its image is cut off, in the frame it has. */
    readonly crop?: ImageCrop;
  }[];
}
/** A picture from a file of the session, at its own aspect, in a placeholder's place or a box. */
export interface AddPicture {
  readonly op: "add_picture";
  /** A slide, or an empty picture or content placeholder of one, whose place it takes. */
  readonly anchor: AnchorId;
  readonly image: FileId;
  /** Its name in the file; absent: the image file's. */
  readonly name?: string;
  readonly alt: string;
  /** The box it is fitted into; null: the placeholder's or the content area. */
  readonly box: Box | null;
  /** What of it is cut off; "fill": what overhangs its box, which it then fills. */
  readonly crop?: ImageCrop | "fill";
  /** The empty placeholder it goes in, by its name on the slide, as `right`. */
  readonly into?: string;
}
/** A drawing typed as SVG, as native shapes in one group, in a placeholder's place, a box or the free part of a slide. */
export interface AddDrawing {
  readonly op: "add_drawing";
  /** A slide, or an empty content placeholder of one, whose place it takes. */
  readonly anchor: AnchorId;
  /** SVG elements, or a whole `svg`; one unit is a point where it names no area of its own. */
  readonly svg: string;
  readonly alt: string;
  /** The group's name; null: the one the drawing says, else "Drawing N". */
  readonly name: string | null;
  /** The box it is drawn inside; null: the placeholder's or the content area's free part. */
  readonly area: Box | null;
}
/** Colours are a ColorRef, written as sent, or six hex digits. */
/** A font, size, colour or alignment of null takes the unit's own off, so its layout's shows again. */
export interface LookProps {
  /** "+heading", "+body", or a face the deck uses: that of every letter the words hold (FormatRuns.fonts). */
  readonly font?: string | null;
  /** The face of the letters of one script alone, over `font`. */
  readonly fonts?: { readonly latin?: string | null; readonly eastAsia?: string | null; readonly complex?: string | null };
  readonly sizePt?: number | null;
  readonly bold?: boolean;
  readonly italic?: boolean;
  readonly underline?: boolean;
  readonly color?: string | null;
  readonly fill?: string | null;
  /** The line round a shape, or a line's own, its dashes and arrowheads kept; null: none. */
  readonly outline?: { readonly pt: number; readonly color: string } | null;
  /** Where a shape's words stand in its height. */
  readonly anchored?: "top" | "middle" | "bottom";
  readonly align?: "left" | "center" | "right" | "justify" | null;
  /** Its paragraphs' lines, as a multiple of single spacing. */
  readonly lineSpacing?: number | null;
  /** The points of space before and after its paragraphs. */
  readonly spaceBefore?: number | null;
  readonly spaceAfter?: number | null;
  /** A bullet character, "none", or the number the paragraph's list starts with: "1.", "1)", "a." or "a)". */
  readonly bullet?: string;
}
export type StyleOp =
  | {
      readonly op: "set_look";
      readonly set: LookProps;
      readonly departure: boolean;
      readonly fontAsked: boolean;
      /**
       * The colours as ao's folder says them: words their body gives the colour lose their own, and a hex is written
       * as six hex digits, not as the theme colour it equals.
       */
      readonly asSaid: boolean;
      /**
       * How the words of a target that has several sizes take `sizePt`; absent, every word takes it. "in proportion":
       * the size most of them have becomes it and the others keep their proportion to it. A number: the smallest
       * becomes `sizePt` and the largest that number, the others between; words of one size are refused it.
       */
      readonly upTo?: "in proportion" | number;
      readonly targets: readonly (
        | { readonly class: ClassId }
        | { readonly anchor: AnchorId; readonly expect: string }
      )[];
    }
  /** Slides or pieces. */
  | { readonly op: "match"; readonly scope: readonly AnchorId[] | "deck" }
  | {
      readonly op: "set_theme";
      readonly colors: Readonly<
        Partial<Record<ThemeSlot, { readonly expect: string; readonly to: string }>>
      >;
      readonly fonts: {
        readonly heading?: { readonly expect: string; readonly to: string };
        readonly body?: { readonly expect: string; readonly to: string };
      };
      readonly fontAsked: boolean;
      /** A master's label; absent: every master whose theme holds `expect` now. */
      readonly master?: string;
    }
  | SetFile;
export type DeckChartOp =
  | {
      /** A chart's data: each named series set or added, those in `remove` taken out; `categories` the whole list. */
      readonly op: "chart_data";
      readonly anchor: AnchorId;
      readonly expect: string;
      readonly categories?: readonly string[];
      readonly series: readonly DeckChartSeriesAgain[];
      readonly remove: readonly string[];
      /** `series` is every series of the chart, in its order, each under the name it now takes; its look stays. */
      readonly inPlace?: true;
      /**
       * "position", or absent: the nth series after the op draws in the colour the nth drew before; "series": each
       * kept series keeps its own colour and a new one takes a removed one's.
       */
      readonly colours?: "position" | "series";
      /** Every series the chart holds after the op, by name, in the order it draws them; absent: new ones last. */
      readonly order?: readonly string[];
      /**
       * For a chart whose names do not tell its series apart, in place of `remove` and `order`: every series it holds
       * after the op, in the order it draws them, one of its own by its place from 0, a new one by its name. A series
       * given with `keptOf` is then the one at that place.
       */
      readonly after?: readonly (number | string)[];
      /** The value axis's format code, and its points'. */
      readonly numberFormat?: string;
    }
  | {
      readonly op: "add_chart";
      readonly kind: NewChartKind;
      readonly slide: AnchorId;
      /** An empty placeholder of the slide by its name ("content", "right"); null: at `box`. */
      readonly into: string | null;
      readonly box: Box | null;
      readonly title: string | null;
      readonly categories: readonly string[];
      readonly series: readonly DeckChartSeriesIn[];
      /** null: said from its type and title. */
      readonly alt: string | null;
      /** The values' format code, "$#,##0"; null: separators, and the sign the chart's words name. */
      readonly numberFormat: string | null;
      /** A bar or column chart's series one on another; absent: side by side. */
      readonly stack?: ChartStack;
      /** Its series drawn otherwise than the chart's kind, or on a second value axis. */
      readonly places?: readonly NamedPlace[];
      /** Its value axis and gridlines are drawn, and no values at its points, however few it has. */
      readonly axes?: true;
    }
  | ChartLookOp;
/** What a slide's background is of: a colour, or a picture that covers the slide, a session file or a media part's name. */
export type SlideGround =
  | { readonly color: string }
  | { readonly image: FileId }
  | { readonly media: string };
export type SlideOp =
  | SetFooters
  | AddMasterPicture
  | EditMasterPiece
  | SetDrawnPicture
  | SetDrawnWords
  | {
      readonly op: "add_slide";
      readonly layout: string;
      readonly after: AnchorId | "start";
      /** Absent: the master of the slide `after` names, or of slide 1. */
      readonly master?: string;
      /** A placeholder's text, a table or a chart for a content placeholder. */
      readonly fill: Readonly<
        Record<
          string,
          string | readonly (string | NewParagraph)[] | { readonly table: NewTable } | ChartFill
        >
      >;
      readonly notes: string | null;
      readonly section?: string;
      /** The placeholders of the layout the slide is made without, by name. */
      readonly leave?: readonly string[];
    }
  | {
      readonly op: "duplicate_slide";
      readonly slide: AnchorId;
      readonly expect: string;
      /** null: right after its source. */
      readonly after: AnchorId | "start" | null;
      /** Applied to the copy only, each once or more, by the word diff. */
      readonly replace: readonly { readonly expect: string; readonly replace: string }[];
    }
  | {
      readonly op: "move_slide";
      readonly slide: AnchorId;
      readonly expect: string;
      readonly after: AnchorId | "start";
      readonly section?: string;
    }
  | {
      readonly op: "delete_slide";
      readonly slide: AnchorId;
      readonly expect: string;
      readonly links: "refuse" | "remove";
    }
  | {
      readonly op: "hide_slide" | "unhide_slide";
      readonly slide: AnchorId;
      readonly expect: string;
    }
  /** The slide's own background; null takes it off, so that its layout's shows. */
  | {
      readonly op: "set_background";
      readonly slide: AnchorId;
      readonly expect: string;
      readonly ground: SlideGround | null;
    }
  | {
      readonly op: "apply_layout";
      readonly slide: AnchorId;
      readonly expect: string;
      readonly layout: string;
      /** Piece anchor to placeholder name. */
      readonly put: Readonly<Record<string, string>>;
    }
  /**
   * A placeholder of the slide's own layout that the slide does not hold, made with these paragraphs. `before`: the
   * piece it is read before and drawn behind; absent, it is read last and drawn in front. `replaces`: a text box of
   * the slide that goes first. "footer" and "slide number" name the slide's own, made with no paragraphs as the deck's
   * footer words, or the field a number is.
   */
  | {
      readonly op: "add_placeholder";
      readonly slide: AnchorId;
      readonly expect: string;
      readonly name: string;
      readonly paragraphs: readonly NewParagraph[];
      readonly before?: AnchorId;
      readonly replaces?: AnchorId;
    }
  /** Section `name` from this slide on: a new section, or that section's first slide moved here. */
  | {
      readonly op: "section_start";
      readonly name: string;
      readonly slide: AnchorId;
      readonly expect: string;
    }
  | { readonly op: "section_rename"; readonly name: string; readonly to: string }
  /** Its slides join the section before it, or the next when it is the first. */
  | { readonly op: "section_delete"; readonly name: string };
