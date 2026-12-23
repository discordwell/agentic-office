// The deck model: what readDeck builds from a presentation package. Internal to the service; outside the core a deck
// is the opaque OpenDeck of contracts/src/core.ts, and the value types the contracts also name come from
// contracts/src/deck/model-values.ts. Every element the writer may splice keeps its Span.
import type {
  ColorValue,
  HiddenDeckFact,
  KeptDeckPart,
  PhType,
  PieceKind,
  PlaceholderName,
} from "@agentic-office/contracts";
import type { Box, Emu, MappedSlot, PartName, SlideKey, ThemeSlot } from "@agentic-office/types";
import type { SiteForm } from "../connect/guides.ts";
import type { OutlineForm } from "../fit/outline.ts";
import type { AreaForm } from "../fit/text-area.ts";
import type { ThemeFontScheme } from "../styles/theme.ts";
import type { ListStyle, RunProps, TextBody, TimingModel } from "./model-text.ts";
import type { Even } from "./image-even.ts";

export type * from "./model-text.ts";

/** An element in its part: source offsets [from, to) of its start through its end tag, and its start tag's token. */
export interface Span {
  readonly part: PartName;
  readonly from: number;
  readonly to: number;
  readonly token: number;
}

/** A colour map: tx1, bg1, tx2, bg2 and the six accents and two links, each to the theme slot it draws. */
export type ColorMap = Readonly<
  Record<MappedSlot | Exclude<ThemeSlot, "dk1" | "lt1" | "dk2" | "lt2">, ThemeSlot>
>;

export interface DeckModel {
  /** The presentation part. */
  readonly part: PartName;
  /** p:sldSz; 12,192,000 × 6,858,000 is 13.33 × 7.50 in. */
  readonly size: { readonly cx: Emu; readonly cy: Emu; readonly type: string | null };
  /** p:sldMasterIdLst order. */
  readonly masters: readonly MasterModel[];
  /** p:sldIdLst order, never part-name order. */
  readonly slides: readonly SlideModel[];
  /** p14:sectionLst. */
  readonly sections: readonly {
    readonly name: string;
    readonly id: string;
    readonly slides: readonly SlideKey[];
  }[];
  /** p:custShow; its p:sld entries are relationship ids of the presentation part. null: it resolves to no slide. */
  readonly customShows: readonly {
    readonly name: string;
    readonly id: number;
    readonly entries: readonly { readonly rel: string; readonly slide: SlideKey | null }[];
  }[];
  /** body: p:notesStyle. Notes take their look from the notes master, its theme and its colour map. */
  readonly notesMaster: {
    readonly part: PartName;
    readonly body: ListStyle | null;
    readonly theme: ThemeModel;
    readonly clrMap: ColorMap;
    readonly placeholders: readonly PlaceholderModel[];
  } | null;
  /** p:defaultTextStyle. */
  readonly defaultTextStyle: ListStyle | null;
  /** ppt/tableStyles.xml, by style id; its default style id. */
  readonly tableStyles: {
    readonly styles: ReadonlyMap<string, TableStyleModel>;
    readonly def: string | null;
  };
  /** Kept bytes. */
  readonly embeddedFonts: readonly {
    readonly typeface: string;
    readonly parts: readonly PartName[];
  }[];
  /** docProps/app.xml. */
  readonly savedBy: { readonly app: string | null; readonly version: string | null };
  readonly kept: readonly KeptDeckPart[];
  readonly hidden: readonly HiddenDeckFact[];
  readonly macros: boolean;
}

export interface MasterModel {
  readonly part: PartName;
  readonly theme: ThemeModel;
  /** The theme's name; "master N", in p:sldMasterIdLst order, when names repeat or are empty. */
  readonly label: string;
  readonly clrMap: ColorMap;
  /** p:txStyles; `other` is read and kept, and no chain uses it. */
  readonly txStyles: {
    readonly title: ListStyle | null;
    readonly body: ListStyle | null;
    readonly other: ListStyle | null;
  };
  readonly placeholders: readonly PlaceholderModel[];
  /** p:sldLayoutIdLst order. */
  readonly layouts: readonly LayoutModel[];
  /** Drawn on every slide whose layout shows master shapes; read only. */
  readonly shapes: readonly PieceModel[];
  /** p:hf: which footer placeholders the master turns on for its slides; null when it has none. */
  readonly hf: HeaderFooter | null;
}

/** p:hf's switches, each true when its attribute is absent (pml.xsd CT_HeaderFooter). */
export interface HeaderFooter {
  readonly sldNum: boolean;
  readonly hdr: boolean;
  readonly ftr: boolean;
  readonly dt: boolean;
}

export interface ThemeModel {
  readonly part: PartName | null;
  readonly name: string;
  /** RRGGBB; a sysClr slot takes its lastClr. */
  readonly colors: Readonly<Record<ThemeSlot, string>>;
  readonly fonts: ThemeFontScheme;
}

export interface LayoutModel {
  readonly part: PartName;
  /** <p:cSld name>, as PowerPoint shows it. */
  readonly name: string;
  /** <p:sldLayout type>; an editor's save types many layouts blank, so the view leads with the name. */
  readonly type: string | null;
  readonly clrMapOvr: ColorMap | null;
  readonly placeholders: readonly PlaceholderModel[];
  readonly showMasterShapes: boolean;
  readonly shapes: readonly PieceModel[];
}

export interface PlaceholderModel {
  /** An absent type is obj, an absent idx is 0 (pml.xsd CT_Placeholder). */
  readonly type: PhType;
  readonly idx: number;
  /** What the view prints and fill and put take. */
  readonly name: PlaceholderName;
  /** null: it inherits its box from the master. */
  readonly box: Box | null;
  /** The fill it or its style sets, which a slide's placeholder with none of its own draws. */
  readonly fill: PieceModel["fill"];
  readonly lstStyle: ListStyle | null;
  readonly bodyPr: TextBody["bodyPr"] | null;
  /** The text of the placeholder on its layout or master: a prompt, or empty. */
  readonly text: TextBody | null;
  readonly src: Span;
}

export interface SlideModel {
  readonly key: SlideKey;
  /** The presentation part's relationship id that names it. */
  readonly rel: string;
  readonly part: PartName;
  readonly layout: PartName;
  readonly master: PartName;
  /** <p:sld show="0">. */
  readonly hidden: boolean;
  /** null: masterClrMapping. */
  readonly clrMapOvr: ColorMap | null;
  /** <p:sld showMasterSp>. */
  readonly showMasterShapes: boolean;
  /** spTree order: back to front. */
  readonly pieces: readonly PieceModel[];
  readonly notes: { readonly part: PartName; readonly body: TextBody | null } | null;
  /** Kept bytes, often inside mc:AlternateContent. */
  readonly transition: { readonly kind: string; readonly src: Span } | null;
  readonly timing: TimingModel | null;
  /** p14:creationId; dropped by an editor's save. */
  readonly creationId: number | null;
  readonly ext: readonly { readonly uri: string; readonly known: boolean; readonly src: Span }[];
}

export interface Xfrm {
  readonly x: Emu;
  readonly y: Emu;
  readonly cx: Emu;
  readonly cy: Emu;
  /** Degrees. */
  readonly rot: number;
  readonly flipH: boolean;
  readonly flipV: boolean;
  /** a:chOff and a:chExt on a group. */
  readonly child: { readonly x: Emu; readonly y: Emu; readonly cx: Emu; readonly cy: Emu } | null;
}

/** a:srcRect, in thousandths of a percent. */
export interface Crop {
  readonly l: number;
  readonly t: number;
  readonly r: number;
  readonly b: number;
}

/** A shape's, a cell's or a table style's fill: a colour, what else is drawn, or "inherited" where it states none. */
export type Fill = ColorValue | "none" | "picture" | "gradient" | "pattern" | "inherited";

export interface TableCell {
  readonly text: TextBody;
  /** a:tcPr's own fill. */
  readonly fill: Fill;
  readonly gridSpan: number;
  readonly rowSpan: number;
  readonly hMerge: boolean;
  readonly vMerge: boolean;
  /** a:tcPr marL, marR, marT, marB: the cell's insets, not its a:bodyPr. */
  readonly insets: {
    readonly l: Emu | null;
    readonly r: Emu | null;
    readonly t: Emu | null;
    readonly b: Emu | null;
  };
  readonly anchor: "t" | "ctr" | "b" | null;
  /** a:tcPr vert: which way its text runs, "vert270" upright; null for level. */
  readonly vert: string | null;
  readonly src: Span;
}
export interface TableRow {
  readonly h: Emu;
  readonly cells: readonly TableCell[];
}
/** a:tblPr's band flags. */
export interface TableFlags {
  readonly firstRow: boolean;
  readonly firstCol: boolean;
  readonly lastRow: boolean;
  readonly lastCol: boolean;
  readonly bandRow: boolean;
  readonly bandCol: boolean;
}
export type TableBand =
  | "wholeTbl"
  | "band1H"
  | "band2H"
  | "band1V"
  | "band2V"
  | "lastCol"
  | "firstCol"
  | "lastRow"
  | "firstRow"
  | "seCell"
  | "swCell"
  | "neCell"
  | "nwCell";
/** One band's a:tcTxStyle: the text look a table style gives a cell. */
export interface TableTextStyle {
  readonly bold: boolean | null;
  readonly italic: boolean | null;
  readonly font: { readonly theme: "major" | "minor" } | { readonly name: string } | null;
  readonly color: ColorValue | null;
}
export interface TableStyleModel {
  readonly id: string;
  readonly name: string;
  readonly bands: ReadonlyMap<TableBand, TableTextStyle>;
  /** Each band's a:tcStyle fill, where it states one; and a:tblBg's, drawn behind the whole table. */
  readonly fills: ReadonlyMap<TableBand, Fill>;
  readonly back: Fill;
}

/** What a chart, SmartArt, OLE object, ink or media piece shows: the parts it reaches, and "chart, clustered column, 2 series × 4 categories". */
export interface KeptPiece {
  readonly parts: readonly PartName[];
  readonly summary: string;
  /** A chart whose own ground is set to no fill: what is behind shows wherever it draws nothing. */
  readonly unfilled: boolean;
}

export interface PieceModel {
  /** p:cNvPr id. An editor's save renumbers it and some inputs repeat one, so it is never an address. */
  readonly fileId: number;
  readonly name: string;
  /** p:cNvPr descr. */
  readonly alt: string | null;
  /** p:cNvPr title: the alt text's title, which a screen reader may speak with the description. */
  readonly altTitle: string | null;
  /** p:cNvPr a:hlinkClick: where a click on the piece leads. */
  readonly link?: RunProps["link"];
  readonly hidden: boolean;
  readonly kind: PieceKind;
  readonly placeholder: { readonly type: PhType; readonly idx: number } | null;
  /** The piece's own; null: inherited. Never null on a p:graphicFrame, whose p:xfrm pml.xsd requires. */
  readonly xfrm: Xfrm | null;
  /** Effective, on the slide, after inheritance and every enclosing group's transform. */
  readonly box: Box;
  /** Where the box came from; "none": the chain gives none, the box is zero and the view prints `box unknown`. */
  readonly boxFrom: "slide" | "layout" | "master" | "none";
  readonly rotation: number;
  readonly flipH: boolean;
  readonly flipV: boolean;
  /** a:prstGeom prst, or "custom". */
  readonly geometry: string | null;
  /** a:prstGeom's a:avLst guides written as "val N", by name: a rounded rectangle's corner is "adj". */
  readonly adjusts?: Readonly<Record<string, number>>;
  /** A drawn shape's own connection sites: a:custGeom's a:cxnLst and the guides it names. */
  readonly ownSites?: SiteForm;
  /** A drawn shape's own filled paths: a:custGeom's a:pathLst and the guides it names. */
  readonly ownPaths?: OutlineForm;
  /** A drawn shape's own text area: a:custGeom's a:rect and the guides it names; absent where that is its whole box. */
  readonly ownArea?: AreaForm;
  readonly fill: Fill;
  /**
   * p:style: its a:fontRef's theme font and colour, which a free shape's text takes past its own run, paragraph and
   * list style, and its a:fillRef's colour, which a shape with no fill of its own draws when the reference names a
   * fill style.
   */
  readonly style: {
    readonly font: "major" | "minor" | null;
    readonly fontColor: ColorValue | null;
    readonly fill: ColorValue | null;
  } | null;
  /** Whether it draws an outline: its own a:ln's fill, else its p:style's a:lnRef. */
  readonly outline: boolean;
  readonly text: TextBody | null;
  /** A group's members; their xfrm is in the group's child space. */
  readonly children: readonly PieceModel[];
  readonly picture: {
    readonly media: PartName | null;
    readonly rel: string;
    readonly crop: Crop;
    readonly linked: boolean;
    readonly pixels: { readonly w: number; readonly h: number } | null;
    /** The way its image can stretch with nothing a reader sees change (image-even.ts); null for any other. */
    readonly even: Even | null;
  } | null;
  readonly table: {
    readonly cols: readonly Emu[];
    readonly rows: readonly TableRow[];
    readonly style: string | null;
    readonly flags: TableFlags;
    /** a:tblPr's own fill, drawn behind the cells. */
    readonly fill: Fill;
  } | null;
  /**
   * a:stCxn and a:endCxn: the ids of the pieces it is glued to, and the connection site of each (idx); `heads`: whether
   * its line has an arrowhead at its start and at its end (a:headEnd, a:tailEnd).
   */
  readonly connector: {
    readonly start: number | null;
    readonly end: number | null;
    readonly startSite: number | null;
    readonly endSite: number | null;
    readonly heads: { readonly start: boolean; readonly end: boolean };
    /** The preset dash its own a:ln gives. */
    readonly dash: string | null;
  } | null;
  readonly kept: KeptPiece | null;
  /** Inside mc:AlternateContent: read only. */
  readonly alternate: boolean;
  readonly src: Span;
}
