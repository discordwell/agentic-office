// What the bench's PresentationML reader returns. Lengths are EMU as the file writes them, sizes hundredths of a
// point, angles degrees. A property is undefined where the file does not state it: the resolver (pptx/inherit)
// gives each its effective value.
import type { FontRef, PhType, PieceKind } from "@agentic-office/contracts";

export type DeckRefusal =
  /** Neither a ZIP archive nor a compound file. */
  | "not_zip"
  /** A compound file with an EncryptedPackage stream: an encrypted OOXML deck. */
  | "encrypted"
  /** A compound file with no EncryptedPackage: a binary deck such as .ppt. */
  | "legacy_binary"
  /** The archive cannot be read: a bad directory, a bad entry, a CRC that differs. */
  | "zip_corrupt"
  /** A part the reader parses declares a DTD, which OPC forbids (ECMA-376 Part 2). */
  | "dtd"
  /** A part the reader needs is not well-formed, namespace-valid XML. */
  | "xml_malformed"
  /** No officeDocument relationship leads to a PresentationML presentation part. */
  | "no_presentation"
  /** The presentation is in Strict's namespaces (ECMA-376 Part 1, Annex A), which this reader does not map. */
  | "strict"
  /** The presentation lists a slide whose relationship or part the archive does not hold. */
  | "missing_part";

export interface Rel {
  readonly id: string;
  /** The relationship type's last path segment, so transitional and Microsoft URIs of one kind agree. */
  readonly type: string;
  readonly target: string;
  readonly external: boolean;
  readonly part: string | null;
}

/** a:srgbClr, a:schemeClr, a:sysClr, a:prstClr, a:hslClr or a:scrgbClr, with its modifiers in order. */
export type ColorRead =
  | { readonly kind: "scheme"; readonly slot: string; readonly mods: readonly Mod[] }
  | { readonly kind: "rgb"; readonly rgb: string; readonly mods: readonly Mod[] }
  | {
      readonly kind: "system";
      readonly name: string;
      readonly lastClr: string | null;
      readonly mods: readonly Mod[];
    }
  | { readonly kind: "preset"; readonly name: string; readonly mods: readonly Mod[] };
export interface Mod {
  readonly name: string;
  /** In thousandths of a percent, as stored. */
  readonly val: number;
}

export type Spacing = { readonly pct: number } | { readonly pts: number };
export type Bullet =
  | { readonly kind: "none" }
  | { readonly kind: "char"; readonly char: string; readonly font: string | null }
  | { readonly kind: "auto"; readonly scheme: string; readonly start: number }
  | { readonly kind: "picture" };

export interface RunProps {
  /** a:latin typeface as written, "+mj-lt" included. */
  readonly latin?: string;
  readonly ea?: string;
  readonly cs?: string;
  readonly size?: number;
  readonly bold?: boolean;
  readonly italic?: boolean;
  readonly underline?: string;
  readonly strike?: string;
  readonly caps?: "none" | "small" | "all";
  readonly color?: ColorRead;
  readonly spacing?: number;
  readonly baseline?: number;
  readonly link?: { readonly rel: string | null; readonly action: string | null };
}

export interface ParaProps {
  readonly align?: "l" | "ctr" | "r" | "just" | "dist";
  readonly marL?: number;
  readonly indent?: number;
  readonly lineSpacing?: Spacing;
  readonly before?: Spacing;
  readonly after?: Spacing;
  readonly bullet?: Bullet;
  /** The level's default run properties: a:defRPr. */
  readonly defRun?: RunProps;
}

/** By level 1 to 9 (a:lvl1pPr to a:lvl9pPr); level 0 is a:defPPr. */
export type ListStyle = ReadonlyMap<number, ParaProps>;

export type Autofit =
  | { readonly kind: "none" }
  | {
      readonly kind: "shrink";
      readonly fontScale: number | null;
      readonly lnSpcReduction: number | null;
    }
  | { readonly kind: "grow" };

export interface BodyProps {
  readonly wrap?: "square" | "none";
  readonly lIns?: number;
  readonly tIns?: number;
  readonly rIns?: number;
  readonly bIns?: number;
  readonly anchor?: "t" | "ctr" | "b" | "just" | "dist";
  readonly vert?: string;
  readonly numCol?: number;
  readonly spcCol?: number;
  readonly autofit?: Autofit;
  readonly warp?: string;
}

export type RunRead =
  | { readonly kind: "text"; readonly text: string; readonly props: RunProps }
  | { readonly kind: "break"; readonly props: RunProps }
  | {
      readonly kind: "field";
      readonly type: string;
      readonly text: string;
      readonly props: RunProps;
    }
  | { readonly kind: "math"; readonly text: string };

export interface ParagraphRead {
  /** 1 to 9: a:pPr lvl plus 1. */
  readonly level: number;
  readonly props: ParaProps;
  readonly runs: readonly RunRead[];
  /** a:endParaRPr. */
  readonly end: RunProps | null;
}

export interface TextBodyRead {
  readonly bodyPr: BodyProps;
  readonly lstStyle: ListStyle | null;
  readonly paragraphs: readonly ParagraphRead[];
}

export interface XfrmRead {
  readonly x: number;
  readonly y: number;
  readonly cx: number;
  readonly cy: number;
  readonly rot: number;
  readonly flipH: boolean;
  readonly flipV: boolean;
  /** a:chOff and a:chExt, on a group. */
  readonly child: {
    readonly x: number;
    readonly y: number;
    readonly cx: number;
    readonly cy: number;
  } | null;
}

export interface CellRead {
  readonly text: TextBodyRead | null;
  readonly gridSpan: number;
  readonly rowSpan: number;
  readonly hMerge: boolean;
  readonly vMerge: boolean;
  /** a:tcPr marL, marR, marT, marB and anchor. */
  readonly insets: {
    readonly l?: number;
    readonly r?: number;
    readonly t?: number;
    readonly b?: number;
  };
  readonly anchor: string | null;
}
export interface TableRead {
  readonly cols: readonly number[];
  readonly rows: readonly { readonly h: number; readonly cells: readonly CellRead[] }[];
  readonly style: string | null;
  /** a:tblPr's band flags, each false when absent. */
  readonly bands: Readonly<Record<TableBand, boolean>>;
}
export type TableBand = "firstRow" | "firstCol" | "lastRow" | "lastCol" | "bandRow" | "bandCol";

/** p:style: a:fontRef's idx and colour, and whether a:fillRef and a:lnRef draw anything. */
export interface ShapeStyle {
  readonly fontRef: { readonly idx: string; readonly color: ColorRead | null } | null;
  readonly fillIdx: number;
  readonly lineIdx: number;
}

export type FillRead =
  | { readonly kind: "none" }
  | { readonly kind: "solid"; readonly color: ColorRead }
  | { readonly kind: "gradient" | "picture" | "pattern" | "group" };

export interface PieceRead {
  readonly element: "sp" | "pic" | "graphicFrame" | "grpSp" | "cxnSp" | "contentPart";
  readonly kind: PieceKind;
  /** p:cNvPr id: never an address, since an editor's save renumbers it. */
  readonly id: number;
  readonly name: string;
  readonly alt: string | null;
  readonly hidden: boolean;
  readonly placeholder: { readonly type: PhType; readonly idx: number } | null;
  readonly xfrm: XfrmRead | null;
  readonly geometry: string | null;
  /** The shape's own fill; undefined when it states none. */
  readonly fill?: FillRead;
  /** The shape's own line: true when it draws one, false for a:noFill, undefined when unstated. */
  readonly line?: boolean;
  readonly style: ShapeStyle | null;
  readonly text: TextBodyRead | null;
  readonly children: readonly PieceRead[];
  readonly picture: {
    readonly rel: string;
    readonly linked: boolean;
    readonly crop: {
      readonly l: number;
      readonly t: number;
      readonly r: number;
      readonly b: number;
    };
  } | null;
  readonly table: TableRead | null;
  readonly connector: { readonly start: number | null; readonly end: number | null } | null;
  /** The graphic data's URI and the relationship ids it names: a chart, SmartArt, OLE object or media. */
  readonly graphic: { readonly uri: string; readonly rels: readonly string[] } | null;
  readonly link: { readonly rel: string | null; readonly action: string | null } | null;
  /** Read from inside mc:AlternateContent's chosen branch. */
  readonly alternate: boolean;
}

export interface TimingTarget {
  readonly spid: number;
  /** p:txEl/p:pRg st and end, from 0. */
  readonly paragraphs: readonly [number, number] | null;
}
export interface EffectRead {
  readonly presetClass: string | null;
  readonly presetId: number | null;
  readonly presetSubtype: number | null;
  readonly nodeType: string | null;
  readonly targets: readonly TimingTarget[];
}
export interface TimingRead {
  /** Every p:cTn with a presetClass, in document order. */
  readonly effects: readonly EffectRead[];
  /** p:bldP and p:bldGraphic: spid and build kind. */
  readonly builds: readonly { readonly spid: number; readonly build: string }[];
  /** Every spid timing names anywhere: targets, media nodes and triggers. */
  readonly spids: readonly number[];
  readonly ranges: readonly TimingTarget[];
}

export type ClrMap = Readonly<Record<string, string>>;

export interface ThemeRead {
  readonly part: string;
  readonly name: string;
  /** dk1 to folHlink as RRGGBB; a sysClr slot takes its lastClr. */
  readonly colors: Readonly<Record<string, string>>;
  readonly fonts: {
    readonly major: { readonly latin: string; readonly ea: string; readonly cs: string };
    readonly minor: { readonly latin: string; readonly ea: string; readonly cs: string };
  };
}

export interface LayoutRead {
  readonly part: string;
  readonly name: string;
  readonly type: string | null;
  readonly clrMapOvr: ClrMap | null;
  readonly showMasterShapes: boolean;
  readonly pieces: readonly PieceRead[];
}

export interface MasterRead {
  readonly part: string;
  readonly name: string;
  readonly theme: ThemeRead | null;
  readonly clrMap: ClrMap;
  readonly txStyles: {
    readonly title: ListStyle | null;
    readonly body: ListStyle | null;
    readonly other: ListStyle | null;
  };
  readonly pieces: readonly PieceRead[];
  readonly layouts: readonly LayoutRead[];
}

export interface SlideRead {
  /** p:sldId id. */
  readonly id: number;
  readonly part: string;
  readonly layout: string | null;
  readonly master: string | null;
  readonly hidden: boolean;
  readonly clrMapOvr: ClrMap | null;
  readonly pieces: readonly PieceRead[];
  readonly notes: { readonly part: string; readonly pieces: readonly PieceRead[] } | null;
  readonly timing: TimingRead | null;
  /** p:transition as canonical JSON, inside or outside mc:AlternateContent. */
  readonly transition: string | null;
  readonly rels: readonly Rel[];
}

export interface TableStyleRead {
  readonly id: string;
  /** By style part (wholeTbl, band1H, firstRow and the rest): a:tcTxStyle's b, i, font and colour. */
  readonly parts: ReadonlyMap<
    string,
    {
      readonly bold?: boolean;
      readonly italic?: boolean;
      readonly font?: FontRef;
      readonly color?: ColorRead;
    }
  >;
}

export interface DeckPart {
  readonly name: string;
  readonly contentType: string | null;
  /** The relationship types that reach it, from every source. */
  readonly types: readonly string[];
  readonly sources: readonly string[];
  readonly sha256: string;
  /** What an XML part says, hashed without its spelling, relationship ids or chart caches; a binary part's bytes. */
  readonly facts: string;
}

/** A chart part as the bench reads it: what PowerPoint and LibreOffice draw from its caches. */
export interface ChartRead {
  /** The plot elements' local names: "barChart". */
  readonly kinds: readonly string[];
  readonly title: string | null;
  readonly axisTitles: readonly string[];
  readonly series: readonly {
    readonly name: string | null;
    readonly categories: readonly (string | null)[];
    readonly values: readonly (number | null)[];
    readonly labels: readonly string[];
  }[];
}

export interface DeckRead {
  readonly size: { readonly cx: number; readonly cy: number; readonly type: string | null };
  readonly slides: readonly SlideRead[];
  readonly masters: readonly MasterRead[];
  readonly sections: readonly { readonly name: string; readonly slides: readonly number[] }[];
  /** p:custShow: each entry the slide id its r:id resolves to, or null. */
  readonly customShows: readonly {
    readonly name: string;
    readonly slides: readonly (number | null)[];
  }[];
  readonly defaultTextStyle: ListStyle | null;
  readonly notesMaster: {
    readonly part: string;
    readonly pieces: readonly PieceRead[];
    readonly style: ListStyle | null;
    readonly clrMap: ClrMap;
    readonly theme: ThemeRead | null;
  } | null;
  readonly tableStyles: ReadonlyMap<string, TableStyleRead>;
  readonly parts: readonly DeckPart[];
  /** Every chart part a slide reaches, by its part name. */
  readonly charts: ReadonlyMap<string, ChartRead>;
  /** docProps/app.xml's top-level facts by element name, and TitlesOfParts in order. */
  readonly app: {
    readonly facts: Readonly<Record<string, string>>;
    readonly titles: readonly string[];
  } | null;
  readonly main: string;
}

export type DeckReadResult =
  | { readonly kind: "read"; readonly deck: DeckRead; readonly trailing: number }
  | { readonly kind: "refused"; readonly reason: DeckRefusal; readonly detail: string };
