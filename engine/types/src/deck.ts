// Deck units, coordinates and operations, beside DocOp and SheetOp so a caller in another feature reaches them
// without a ring. Every type a DeckOp names lives here or in this package's other files; the contracts re-export
// ThemeSlot, MappedSlot and ColorRef. The schemas are in contracts/src/deck/ops.ts.
import type { Brand } from "@agentic-office/ids";
import type { AnchorId, FileId } from "./ids.ts";
import type {
  ChartFill,
  DeckChartSeriesIn,
  NewChartKind,
  PieceSlots,
  ShapeRow,
} from "./deck-compose.ts";
import type { ChartLookOp, MarkHeader, SetFile } from "./deck-access.ts";
import type { FormatRuns } from "./ops.ts";
import type { ChartStack } from "./sheet.ts";

/** 914,400 per inch, 12,700 per point: the file's own unit. */
export type Emu = Brand<number, "Emu">;
export const EMU_PER_INCH = 914_400;
/** The wire and view unit, to two decimals. */
export const inches = (e: Emu): number => Math.round((e / EMU_PER_INCH) * 100) / 100;
export const emu = (inchesValue: number): Emu => Math.round(inchesValue * EMU_PER_INCH) as Emu;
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
  | PlaceOp
  | PictureOp
  | StyleOp
  | DeckChartOp
  | SlideOp;
/** One paragraph of a new shape's text, with the look it asks for; null: the shape's. */
export interface ShapeParagraph {
  readonly text: string;
  readonly sizePt: number | null;
  readonly bold: boolean | null;
  /** A theme colour by name, as resolved at parse. */
  readonly color: string | null;
}
export type ShapeGeometry = "rect" | "roundRect" | "ellipse" | "chevron" | "line" | "arrow";
export interface NewShape {
  readonly geometry: ShapeGeometry;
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
/** A new table's rows of cell text, the first a header row unless `header` is false. */
export interface NewTable {
  readonly rows: readonly (readonly string[])[];
  readonly header: boolean;
  /** null: each column sized to its text. */
  readonly widths: readonly Emu[] | null;
  /** null: the size the deck's tables or its defaults give. */
  readonly sizePt: number | null;
  /** Its alt text, for people who cannot see it; null: none. */
  readonly alt: string | null;
}
export type TableOp =
  | (NewTable & {
      readonly op: "add_table";
      /** A slide, or an empty placeholder of one, which the table takes the place of. */
      readonly anchor: AnchorId;
      /** null: the placeholder's box, else the box of the slide's empty content placeholder. */
      readonly box: Box | null;
    })
  | {
      readonly op: "edit_table";
      /** A cell of the row or column. */
      readonly anchor: AnchorId;
      /** The cell's text. */
      readonly expect: string;
      readonly edit: "add_row" | "add_column";
      readonly where: "before" | "after";
      /** A row's cells left to right, or a column's top to bottom. */
      readonly cells: readonly string[];
      /**
       * Per new cell, the cell of this table or another whose look it takes, or null for the plain look: the cell
       * beside's with no fill of its own. With none, each takes the look of the cell it is put beside.
       */
      readonly like?: readonly (AnchorId | null)[];
    }
  | {
      readonly op: "edit_table";
      readonly anchor: AnchorId;
      readonly expect: string;
      readonly edit: "delete_row" | "delete_column";
    }
  | {
      readonly op: "edit_table";
      /** A cell of the row moved, which keeps its cells as they are. */
      readonly anchor: AnchorId;
      readonly expect: string;
      readonly edit: "move_row";
      readonly where: "before" | "after";
      /** A cell of the row it goes beside, of the same table. */
      readonly to: AnchorId;
    }
  | {
      readonly op: "edit_table";
      /** The table, or any cell of it. */
      readonly anchor: AnchorId;
      /** The cell's text, or the table's label or first words. */
      readonly expect: string;
      /** Its columns sized to their text, or set. */
      readonly edit: "size_columns";
      /** null: the width it has; "content": its content area's width and left edge; else this width. */
      readonly width: Emu | "content" | null;
      /** One per column, the table then as wide as their sum; null: each column sized to its text. */
      readonly widths: readonly Emu[] | null;
    }
  | {
      readonly op: "edit_table";
      /** The table, or any cell of it. */
      readonly anchor: AnchorId;
      readonly expect: string;
      /** Every run and end mark of its cells set to this size, its rows then as tall as their text needs. */
      readonly edit: "size_text";
      readonly sizePt: number;
    }
  | MarkHeader;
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
}
/** level 1 to 9, as a person counts. */
export interface NewParagraph {
  readonly text: string;
  readonly level?: number;
  readonly like?: AnchorId;
}
export interface InsertParagraphs {
  readonly op: "insert_paragraphs";
  /** A paragraph, a box, notes, or a slide when `box` is given. */
  readonly anchor: AnchorId;
  readonly where: "before" | "after" | "start" | "end";
  readonly paragraphs: readonly NewParagraph[];
  /** A new text box. */
  readonly box?: {
    readonly x: Emu;
    readonly y: Emu;
    readonly w: Emu | null;
    readonly h: Emu | null;
    readonly like: AnchorId | null;
  };
}
/** Paragraphs, bullet groups or pieces. */
export interface DeleteUnits {
  readonly op: "delete_units";
  readonly targets: readonly { readonly anchor: AnchorId; readonly expect: string }[];
}
/** doc.format's action "run" on a deck paragraph, cell or one-paragraph piece. expect absent: the whole paragraph. */
export interface DeckFormatRuns extends Omit<FormatRuns, "op" | "characterStyle" | "clear"> {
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
  readonly order?: "front" | "back" | "forward" | "backward";
  /**
   * Alone: the targets are a row of one size at equal steps; a copy of its last piece follows it per text, and the
   * row and every piece inside its span is scaled along its line so the row keeps its span.
   */
  readonly row?: { readonly add: readonly string[] };
  /** Alone, one target: its copy at this box on the slide, in its group, holding `text` (null: its own). */
  readonly copy?: Box & { readonly text: string | null };
}
/** image null: alt text only. */
export interface PictureOp {
  readonly op: "replace_picture";
  readonly targets: readonly {
    readonly anchor: AnchorId;
    readonly expect: string;
    readonly image: FileId | null;
    readonly fit: "fill" | "fit";
    /** "keep" keeps the old alt text. */
    readonly alt: string;
    /** The alt text's title (p:cNvPr title), "" to take it out; absent keeps it. */
    readonly altTitle?: string;
    /** With no image: the picture it holds drawn again at its own aspect, whole in its frame or cropped to fill it. */
    readonly aspect?: "fit" | "fill";
  }[];
}
/** A picture from a file of the session, at its own aspect, in a placeholder's place or a box. */
export interface AddPicture {
  readonly op: "add_picture";
  /** A slide, or an empty picture or content placeholder of one, whose place it takes. */
  readonly anchor: AnchorId;
  readonly image: FileId;
  readonly alt: string;
  /** The box it is fitted into; null: the placeholder's or the content area. */
  readonly box: Box | null;
}
/** Colours are a ColorRef, written as sent, or six hex digits. */
export interface LookProps {
  /** "+heading", "+body", or a face the deck uses. */
  readonly font?: string;
  readonly sizePt?: number;
  readonly bold?: boolean;
  readonly italic?: boolean;
  readonly underline?: boolean;
  readonly color?: string;
  readonly fill?: string | null;
  readonly align?: "left" | "center" | "right" | "justify";
  /** A bullet character, or "none". */
  readonly bullet?: string;
}
export type StyleOp =
  | {
      readonly op: "set_look";
      readonly set: LookProps;
      readonly departure: boolean;
      readonly fontAsked: boolean;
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
      readonly series: readonly DeckChartSeriesIn[];
      readonly remove: readonly string[];
      /**
       * "position", or absent: the nth series after the op draws in the colour the nth drew before; "series": each
       * kept series keeps its own colour and a new one takes a removed one's.
       */
      readonly colours?: "position" | "series";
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
    }
  | ChartLookOp;
export type SlideOp =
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
    }
  | {
      readonly op: "duplicate_slide";
      readonly slide: AnchorId;
      readonly expect: string;
      /** null: right after its source. */
      readonly after: AnchorId | null;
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
   * the slide that goes first.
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
