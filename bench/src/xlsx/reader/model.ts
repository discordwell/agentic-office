// What the bench's SpreadsheetML reader returns. Rows and columns count from 1. Every fact is as the file states
// it after Strict namespaces are mapped, with nothing the core computes.

/** Why a file is not read. Each is a property of the file, never of the reader's state. */
export type ReadRefusal =
  /** Neither a ZIP archive nor a compound file. */
  | "not_zip"
  /** A compound file that holds an EncryptedPackage stream: an encrypted OOXML file. */
  | "encrypted"
  /** A compound file with no EncryptedPackage: a binary workbook such as .xls. */
  | "legacy_binary"
  /** The archive cannot be read: a bad directory, a bad entry, or data that does not inflate to its size. */
  | "zip_corrupt"
  /** A part the reader parses declares a DTD, which OPC forbids (ECMA-376 Part 2). */
  | "dtd"
  /** A part the reader needs is not well-formed, namespace-valid XML. */
  | "xml_malformed"
  /** No officeDocument relationship leads to a SpreadsheetML workbook part. */
  | "no_workbook"
  /** The workbook relates to a sheet part that the archive does not hold. */
  | "missing_part";

export interface CellAddress {
  readonly row: number;
  readonly col: number;
}
export interface Area {
  readonly top: number;
  readonly left: number;
  readonly bottom: number;
  readonly right: number;
}

/** One run of rich text: its own text and the run properties a reader sees. */
export interface TextRun {
  readonly text: string;
  /** Canonical JSON of the run's font facts, or "" for a run with no rPr. */
  readonly font: string;
}
/** A string as Excel shows it: its own `<t>` and its runs' `<t>`, never its `<rPh>` phonetic runs. */
export interface RichText {
  readonly text: string;
  /** Null for a plain string. */
  readonly runs: readonly TextRun[] | null;
  /** The string carried phonetic runs, which are not part of its text. */
  readonly phonetic: boolean;
}

export type CellValue =
  | { readonly kind: "number"; readonly value: number }
  | { readonly kind: "text"; readonly value: RichText }
  | { readonly kind: "bool"; readonly value: boolean }
  | { readonly kind: "error"; readonly value: string }
  | { readonly kind: "date"; readonly value: string };

export type FormulaKind = "normal" | "shared" | "array" | "dataTable";
/** A cell's `<f>` as stored. A shared follower has text "" and its group's `si`; xlsx/formula expands it. */
export interface StoredFormula {
  readonly kind: FormulaKind;
  readonly text: string;
  readonly ref: string | null;
  readonly si: number | null;
  /** Data tables: the input cells, as stored. */
  readonly r1: string | null;
  readonly r2: string | null;
  readonly dt2D: boolean;
  readonly dtr: boolean;
  readonly aca: boolean;
  readonly ca: boolean;
}

export interface Cell extends CellAddress {
  /** The `t` attribute, "n" when absent. */
  readonly type: string;
  /** A constant's value, or a formula cell's stored value. Null when the cell stores none. */
  readonly value: CellValue | null;
  /** The `<v>` text as stored, or null. */
  readonly raw: string | null;
  readonly formula: StoredFormula | null;
  /** The `s` attribute, 0 when absent. */
  readonly xf: number;
  /** Cell and value metadata indexes: a dynamic array's anchor has `cm`. */
  readonly cm: number | null;
  readonly vm: number | null;
}

export interface RowFacts {
  readonly row: number;
  readonly hidden: boolean;
  readonly height: number | null;
  readonly outline: number;
  readonly xf: number | null;
}
export interface ColFacts {
  readonly min: number;
  readonly max: number;
  readonly width: number | null;
  readonly hidden: boolean;
  readonly outline: number;
  readonly xf: number | null;
}
export interface SheetView {
  /** The frozen or split pane: columns and rows left of and above it, and its state. */
  readonly pane: {
    readonly xSplit: number;
    readonly ySplit: number;
    readonly state: string;
  } | null;
  readonly showGridLines: boolean;
  readonly rightToLeft: boolean;
  readonly zoom: number;
}

/**
 * A conditional format, a data validation or a sparkline, main or `x14`. A conditional format's or a validation's
 * formulas are written for its anchor.
 */
export interface RuleRead {
  readonly kind: "conditional" | "validation" | "sparkline";
  readonly ext: boolean;
  /** Its ranges as stored, space-separated. */
  readonly sqref: string;
  readonly formulas: readonly string[];
  /** Canonical JSON of everything else: type, operator, priority, its dxf's visible facts, messages. */
  readonly facts: string;
}
export interface Hyperlink {
  readonly ref: string;
  /** An external target from the relationship, or null. */
  readonly target: string | null;
  readonly location: string | null;
  readonly display: string | null;
  readonly tooltip: string | null;
}
export interface TableColumnRead {
  readonly name: string;
  readonly calculated: string | null;
  readonly totalsFormula: string | null;
  readonly totalsFunction: string | null;
}
export interface TableRead {
  readonly name: string;
  readonly displayName: string;
  readonly ref: string;
  readonly headerRows: number;
  readonly totalsRows: number;
  readonly columns: readonly TableColumnRead[];
  readonly autoFilter: string | null;
  readonly style: string;
}
export interface NoteRead {
  readonly ref: string;
  readonly author: string;
  readonly text: RichText;
  readonly threaded: boolean;
}
export interface Anchor {
  readonly kind: "twoCell" | "oneCell" | "absolute";
  /** "col,colOff,row,rowOff" for each cell corner, from 0 as the file stores them. */
  readonly from: string | null;
  readonly to: string | null;
  readonly ext: string | null;
}
export interface ChartRead {
  readonly types: readonly string[];
  readonly title: string;
  /** Each series' references: its name, categories and values, as stored formulas. */
  readonly series: readonly (readonly string[])[];
  /** Cached points, counted only, so a check can say they were read. */
  readonly cached: number;
}
export interface DrawingObject {
  readonly anchor: Anchor;
  readonly kind: "chart" | "picture" | "shape" | "group" | "other";
  readonly name: string;
  readonly descr: string;
  /** A picture's media part's SHA-256, or a shape's text. */
  readonly content: string;
  readonly chart: ChartRead | null;
}
export interface PivotRead {
  readonly name: string;
  readonly location: string;
  /** The cache's worksheetSource: "sheet!ref", or a name. */
  readonly source: string;
}

export type SheetKind = "worksheet" | "chartsheet" | "dialogsheet" | "macrosheet";
export interface SheetRead {
  readonly name: string;
  readonly sheetId: number;
  readonly state: "visible" | "hidden" | "veryHidden";
  readonly kind: SheetKind;
  readonly part: string;
  /** Row by row, then column by column, as the file orders them. */
  readonly cells: readonly Cell[];
  readonly rows: readonly RowFacts[];
  readonly cols: readonly ColFacts[];
  readonly view: SheetView | null;
  readonly merges: readonly string[];
  readonly rules: readonly RuleRead[];
  readonly hyperlinks: readonly Hyperlink[];
  readonly autoFilter: string | null;
  readonly tables: readonly TableRead[];
  readonly notes: readonly NoteRead[];
  readonly drawings: readonly DrawingObject[];
  readonly pivots: readonly PivotRead[];
  /** `extLst` blocks the reader does not model, as "uri" and a digest of their XML. */
  readonly extensions: readonly string[];
  readonly protected: boolean;
}

export interface DefinedName {
  readonly name: string;
  /** The sheet a local name belongs to, by name, or null for a workbook name. */
  readonly scope: string | null;
  readonly formula: string;
  readonly hidden: boolean;
}

/** A part reached by a relationship, paired by its source's key, its type and its target. */
export interface PartRead {
  /** "workbook", "sheet:<name>", or "<source key>><type>#<n>" for a part reached from a part, n from 0. */
  readonly key: string;
  readonly type: string;
  readonly part: string;
  readonly contentType: string | null;
  readonly sha256: string;
}

export interface Workbook {
  readonly strict: boolean;
  readonly date1904: boolean;
  readonly fullCalcOnLoad: boolean;
  readonly fullPrecision: boolean;
  readonly sheets: readonly SheetRead[];
  readonly names: readonly DefinedName[];
  /** Visible facts of each `cellXfs` entry, as canonical JSON, by index; and each one's number format code. */
  readonly xfStyles: readonly string[];
  readonly xfFormats: readonly string[];
  readonly parts: readonly PartRead[];
  /** Document property texts: core, app and custom, as "core:title", "custom:<name>" and so on. */
  readonly properties: ReadonlyMap<string, string>;
  /** Every text and attribute value of every XML part, by part name, for absence rules. Read when asked. */
  readonly texts: () => ReadonlyMap<string, readonly string[]>;
}

export type ReadResult =
  | { readonly kind: "read"; readonly workbook: Workbook }
  | { readonly kind: "refused"; readonly reason: ReadRefusal; readonly detail: string };
