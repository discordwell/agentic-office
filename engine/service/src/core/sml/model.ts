// The workbook model: what readWorkbook builds from a package. Internal to the service; the value types contracts
// also name come from contracts/src/sheet/model-values.ts. Every element that the writer may splice keeps the
// source range it came from in its part's text.
import type { LinkedBook } from "./links.ts";
import type {
  CellInput,
  CellValue,
  ColumnRole,
  ColumnType,
  Departure,
  HiddenFact,
  KeptKind,
  RegionSource,
} from "@agentic-office/contracts";
import type {
  Area,
  BorderSide,
  CellAt,
  PageSettings,
  PartName,
  RangeAt,
  SheetKey,
  StyleClassId,
  XfIndex,
} from "@agentic-office/types";
import type { Brand } from "@agentic-office/ids";
import type { Beyond, FormulaForm, FormulaRef } from "../formula/index.ts";
import type { ChartModel } from "./chart-model.ts";
import type { Columns } from "./columns.ts";
import type { PaperFacts } from "./paper-model.ts";
import type { TableModel } from "./table-model.ts";

export type { PaperFacts, TableModel };

export type { CellInput, CellValue, FormulaRef };

/** Offsets into a part's text: [start, end). */
export interface Src {
  readonly start: number;
  readonly end: number;
}

export interface WorkbookModel {
  /** Tab order. */
  readonly sheets: readonly SheetModel[];
  readonly names: readonly DefinedName[];
  readonly styles: StyleTable;
  readonly strings: SharedStrings;
  readonly calc: CalcSettings;
  /** <workbookPr date1904="1">; calcPr has no such attribute. */
  readonly date1904: boolean;
  /** docProps/app.xml: the application and version that saved the file. */
  readonly savedBy: { readonly app: string | null; readonly version: string | null };
  /** Strict OOXML namespaces: read and shown, writes refused. */
  readonly strict: boolean;
  readonly kept: readonly KeptPart[];
  /** The workbooks that formulas of this one read, [1] first, with the values it remembers of them. */
  readonly links: readonly LinkedBook[];
  /** Printed in every map. */
  readonly hidden: readonly HiddenFact[];
  /** The sheet the workbook opens on: activeTab's, or the first one shown where that one is hidden or not there. */
  readonly opens: SheetKey | null;
  /** The workbook part, which every sheet operation splices. */
  readonly part: PartName;
}
export interface CalcSettings {
  readonly calcId: number | null;
  readonly fullCalcOnLoad: boolean;
  readonly mode: "auto" | "manual" | "autoNoTable";
  readonly iterate: boolean;
  /** <calcPr fullPrecision="0">: Excel computes with values as displayed. */
  readonly fullPrecision: boolean;
}
export type SheetKind = "worksheet" | "chartsheet" | "dialogsheet" | "macrosheet";
/**
 * One sheet. Regions are not here: core/regions derives them from this value on each read, and they are never
 * stored in the file.
 */
export interface SheetModel {
  readonly key: SheetKey;
  readonly name: string;
  // null: a <sheet> whose r:id names no relationship. 60825.xlsx in POI lists "Module" with r:id="", an Excel 5 VBA
  // module sheet kept with no part; it reads as an empty, read-only macro sheet.
  readonly part: PartName | null;
  /** Only a worksheet is editable. */
  readonly kind: SheetKind;
  readonly state: "visible" | "hidden" | "veryHidden";
  /** <sheetProtection sheet="1">. */
  readonly protected: boolean;
  /** The ranges Allow Edit Ranges leaves open on a protected sheet, with no password. */
  readonly openRanges: readonly Area[];
  /** The cells that hold an input or a cached value; never read from <dimension>. */
  readonly used: RangeAt | null;
  readonly frozen: { readonly rows: number; readonly cols: number } | null;
  /** The width of a column with none of its own, in Excel's unit (sheet.ts DEFAULT_WIDTH). */
  readonly defaultWidth: number;
  /** The height in points of a row with none of its own; null where the sheet states none. */
  readonly defaultHeight: number | null;
  /** Sparse, by row then column. */
  readonly cells: CellStore;
  readonly rows: ReadonlyMap<number, LineProps>;
  /** The rows whose height someone set by hand (customHeight), which a program that opens the file never sizes. */
  readonly heightsByHand: ReadonlySet<number>;
  /** The rows after which someone set a page to end. */
  readonly breaks: readonly number[];
  /** From <cols>, expanded per column. */
  readonly cols: ReadonlyMap<number, LineProps>;
  /** The columns that Excel makes wider as a figure is typed that they do not show (bestFit). */
  readonly fitted: ReadonlySet<number>;
  readonly merges: readonly RangeAt[];
  readonly tables: readonly TableModel[];
  readonly validations: readonly Validation[];
  readonly conditional: readonly ConditionalFormat[];
  readonly hyperlinks: readonly Hyperlink[];
  readonly autoFilter: RangeAt | null;
  readonly notes: readonly Note[];
  /** The worksheet's extLst children, by URI. */
  readonly ext: readonly ExtBlock[];
  readonly charts: readonly ChartModel[];
  readonly print: PrintFacts;
  readonly paper: PaperFacts;
}
/**
 * A sheet's print set-up (sml/print.ts): the rows repeated atop each printed page, the columns repeated at the left of
 * each, one page wide, landscape, and its other page settings (sml/page-settings.ts).
 */
export interface PrintFacts {
  readonly titleRows: { readonly first: number; readonly last: number } | null;
  readonly titleCols: { readonly first: number; readonly last: number } | null;
  readonly fitWidth: boolean;
  readonly landscape: boolean;
  readonly page: PageSettings;
}
export interface LineProps {
  readonly hidden: boolean;
  readonly outline: number;
  readonly xf: XfIndex | null;
  /** Row height or column width as the file gives it. */
  readonly size: number | null;
}
/** Cells by row and column. */
export interface CellRows {
  get(row: number, col: number): CellModel | undefined;
  /** The row's cells in column order. */
  row(row: number): readonly CellModel[];
  /** Row numbers that hold a cell, ascending. */
  rowNumbers(): readonly number[];
  readonly count: number;
  /** The formulas by their forms, each with the places of its cells among `columns`; a data table's are left out. */
  readonly forms?: ReadonlyMap<FormulaForm, readonly number[]>;
  /** What the cells are made of, in plain numbers, where they are a file's own: for a pass over all of them. */
  readonly columns?: Columns;
  /** The texts that `columns` name by their index. */
  readonly strings?: SharedStrings;
  /** No formula of several cells and no pivot table reaches into them: what a cell shows is its own. */
  readonly isPlain?: boolean;
  /** The form of the formula at a place of `columns`; undefined for a data table's, and where no formula stands. */
  formAt?(place: number): FormulaForm | undefined;
  /** The cell at a place of `columns`; `asValue`: with the value the file stores for it in place of its formula. */
  cell?(place: number, asValue?: boolean): CellModel;
}
/**
 * A sheet's cells. A large sheet's are made as they are asked for, so two askings for one cell may give two objects that
 * say the same; those of a formula cell are one for as long as the store is there.
 */
export interface CellStore extends CellRows {
  /** The cells in pieces of rows, from the top. A piece no write reached is the same object in the next draft. */
  readonly parts: readonly CellRows[];
  /**
   * Stands for a row and all it says: of two versions of a sheet of which one was made of the other, or read beside it, one
   * object where they have the row alike; undefined for no row.
   */
  same(row: number): object | undefined;
  /** Where a cell's <c> element stands: the piece of its part's rows, by its place, and from where to where in it. */
  where(row: number, col: number): { readonly piece: number; readonly from: number; readonly to: number } | undefined;
  /** The piece that holds a row, or that a new row goes into. */
  pieceOf(row: number): number;
}
export interface ExtBlock {
  readonly uri: string;
  readonly known: "x14_cf" | "x14_dv" | "sparklines" | null;
  /** It holds a cell reference: an xm:sqref, an xm:f, or a ref or sqref attribute. */
  readonly refs: boolean;
  /** Where it stands in the text of its part without the rows. */
  readonly src: Src;
}
export interface Hyperlink {
  readonly at: RangeAt;
  readonly target: string;
  readonly external: boolean;
}

export type CellRole =
  | "own"
  | "spill_anchor"
  | "array_master"
  | "spill_member"
  | "array_member"
  | "data_table_member"
  | "pivot_cell";
export interface CellModel {
  readonly at: CellAt;
  /** What a person typed. */
  readonly input: CellInput;
  /** <v> as stored. null: the file holds none. */
  readonly cached: CellValue | null;
  readonly xf: XfIndex;
  readonly formula: FormulaInfo | null;
  /** Cell metadata (dynamic arrays) and value metadata (rich values). */
  readonly cm: number | null;
  readonly vm: number | null;
  /** A string with runs of their own fonts. */
  readonly rich: boolean;
  // spill_anchor and array_master: the formula cell of a spill or legacy array whose ref holds more than one cell. Its
  // members hold only cached results, with no formula and no marker (xlookup.xlsx in POI), so all are read-only.
  readonly role: CellRole;
}
export type FormulaStorage =
  | "plain"
  | "shared_master"
  | "shared_follower"
  | "array"
  | "dynamic_array"
  | "data_table";
export interface FormulaInfo {
  readonly storage: FormulaStorage;
  readonly shared: { readonly si: number; readonly ref: RangeAt } | null;
  /** array and dynamic_array: the ref attribute. */
  readonly spill: RangeAt | null;
  /** <f t="dataTable" ref r1 r2> on its master. */
  readonly dataTable: {
    readonly ref: RangeAt;
    readonly r1: CellAt;
    readonly r2: CellAt | null;
  } | null;
  /** As the file holds it, prefixes included, with no "="; a follower's is translated from its master. */
  readonly stored: string;
  /** The R1C1 form, the key of a formula group: "=RC[-1]-RC[-2]". An unparsed formula's is "=" and its text. */
  readonly relative: string;
  readonly refs: readonly FormulaRef[];
  readonly functions: readonly string[];
  /** environment: NOW, TODAY, RAND, RANDBETWEEN, CELL, INFO. indirect: OFFSET, INDIRECT. */
  readonly volatile: "none" | "environment" | "indirect";
  /** false: the tokenizer could not read it, or it names a sheet the workbook lacks. */
  readonly parsed: boolean;
  /** The cells it reads that none of `refs` names (core/formula). */
  readonly beyond?: Beyond | undefined;
}
/** A run along one axis whose formulas share one relative form; detected by core/regions. */
export interface FormulaGroup {
  readonly first: CellAt;
  readonly last: CellAt;
  readonly axis: "down" | "across";
  readonly relative: string;
  /** "=D5-C5": the form the view prints and the form sheet_fill takes. */
  readonly firstFormula: string;
  readonly cells: number;
  /** Cells inside first..last that depart. */
  readonly breaks: readonly CellAt[];
}

export type NumberFormatKind =
  | "general"
  | "number"
  | "currency"
  | "percent"
  | "date"
  | "time"
  | "text"
  | "other";
export interface FontFacts {
  readonly bold: boolean;
  readonly italic: boolean;
  readonly underline: string | null;
  readonly strike: boolean;
  /** RRGGBB, or null for automatic. */
  readonly color: string | null;
  readonly size: number;
  readonly name: string;
}
export interface AlignFacts {
  readonly horizontal: string | null;
  readonly vertical: string | null;
  readonly indent: number;
  readonly rotation: number;
  readonly wrap: boolean;
}
/** The cellXfs entries that differ in nothing a reader sees. */
export interface StyleClass {
  readonly id: StyleClassId;
  /** Every cellXfs entry with the same visible facts. */
  readonly xfs: readonly XfIndex[];
  /** "$#,##0 · blue font", or the named cell style: "Input". */
  readonly label: string;
  readonly numberFormat: { readonly code: string; readonly kind: NumberFormatKind };
  readonly font: FontFacts;
  /** RRGGBB of a solid fill, or null. */
  readonly fill: string | null;
  readonly border: boolean;
  readonly align: AlignFacts;
  readonly cells: number;
}
/** One cellXfs entry, by its index: a write lands an exact xf. */
/** Each side's line, by the style the file gives it and its colour, null for the automatic one; null for no line. */
export type BorderFacts = {
  readonly [S in BorderSide]: { readonly style: string; readonly color: string | null } | null;
};
export interface XfModel {
  readonly index: XfIndex;
  readonly class: StyleClassId;
  readonly numFmtId: number;
  /** The number format code, built-in ones resolved. */
  readonly code: string;
  readonly protection: { readonly locked: boolean; readonly hidden: boolean };
  /** The named cell style it derives from, or null. */
  readonly style: string | null;
  /** The line on each side of its cell, which a class tells only as a border or none. */
  readonly sides: BorderFacts;
  /** Its font colour and fill written in another form than its cell style's (sml/styles.ts XfFacts.own). */
  readonly own: { readonly color: boolean; readonly fill: boolean };
}
export interface StyleTable {
  readonly classes: readonly StyleClass[];
  readonly xfs: readonly XfModel[];
  /** The file's own <numFmts>, by id. */
  readonly numFmts: ReadonlyMap<number, string>;
  readonly cellStyles: readonly string[];
  readonly dxfs: number;
  /** The theme's colours by Excel's index, lt1 first; [] when the workbook has no theme part. */
  readonly theme: readonly (string | null)[];
  /** The xf of a cell index the file does not hold falls back to 0, as Excel reads it. */
  xf(index: XfIndex): XfModel | undefined;
  classOf(index: XfIndex): StyleClass | undefined;
}
export interface SharedStrings {
  readonly part: PartName | null;
  readonly count: number | null;
  readonly unique: number;
  // text(i): the <si>'s own <t> and the <t> of its <r> runs, joined. Phonetic runs (<rPh>) are not part of the value
  // and are skipped; they stay in the bytes (50299.xlsx in POI holds <rPh><t>ジッコウ</t></rPh> beside the cell text).
  text(i: number): string | undefined;
  indexOf(s: string): number | undefined;
  isRich(i: number): boolean;
  /** A rich item as the file has it, whose runs say more than its text; undefined for a plain one. */
  runs(i: number): string | undefined;
}

/** The table's name, or the range: "Lines!A4:F212". */
export type RegionId = Brand<string, "RegionId">;
export interface Region {
  readonly id: RegionId;
  readonly sheet: SheetKey;
  readonly range: RangeAt;
  readonly source: RegionSource;
  /** low: X-A prints the sheet as X-B does, with "layout: irregular". */
  readonly confidence: "high" | "low";
  readonly title: readonly CellAt[];
  readonly headerRow: number | null;
  readonly data: { readonly first: number; readonly last: number };
  /** A row after the data whose formulas aggregate the data rows above. */
  readonly totalRow: number | null;
  /** The first text column whose data values are all distinct, else null. */
  readonly keyColumn: number | null;
  readonly labelColumns: readonly number[];
  readonly columns: readonly ColumnProfile[];
}
export interface ColumnProfile {
  readonly col: number;
  readonly header: string | null;
  readonly type: ColumnType;
  /** formula: one group covers at least half the data rows. */
  readonly role: ColumnRole;
  readonly group: FormulaGroup | null;
  readonly style: StyleClassId;
  readonly dominantXf: XfIndex;
  readonly validation: Validation | null;
  readonly filled: number;
  /** First 5 listed. */
  readonly blanks: { readonly rows: readonly number[]; readonly more: number };
  /** Text columns with at most 8 distinct values. */
  readonly values: {
    readonly distinct: number;
    readonly top: readonly { readonly text: string; readonly rows: number }[];
  } | null;
  /** Text values of digits with leading zeros: a number into it is refused (type_mismatch). */
  readonly codes: boolean;
  readonly total: {
    readonly at: CellAt;
    readonly formula: string;
    readonly covers: "all_data_rows" | "partial" | "other";
  } | null;
  /** The view prints 8, then the count. */
  readonly departures: readonly Departure[];
}

export interface DefinedName {
  readonly name: string;
  readonly scope: SheetKey | null;
  readonly formula: string;
  readonly refs: readonly FormulaRef[];
  readonly hidden: boolean;
  readonly builtin: "print_area" | "print_titles" | "filter_database" | null;
  readonly src: Src;
}
export interface Validation {
  readonly at: readonly RangeAt[];
  /** any: a rule with no type, which only shows an input message. */
  readonly type: "any" | "list" | "whole" | "decimal" | "date" | "time" | "textLength" | "custom";
  readonly operator: string | null;
  readonly formula1: string;
  readonly formula2: string | null;
  readonly allowBlank: boolean;
  /** Whether Excel refuses an entry that the rule does not take; without it any entry stays. */
  readonly stops: boolean;
  /** What Excel shows beside the cell as somebody picks it, and as it refuses an entry; null for its own words. */
  readonly hint: string | null;
  readonly error: string | null;
  readonly from: "main" | "x14";
  /** A list given as literal text, "a,b,c"; null when the list is a range. */
  readonly listValues: readonly string[] | null;
}
export interface ConditionalFormat {
  readonly at: readonly RangeAt[];
  readonly rules: readonly {
    readonly type: string;
    readonly formulas: readonly string[];
    readonly dxf: number | null;
    readonly priority: number;
    /** What a cellIs rule holds its cells against its formula by, "greaterThan". */
    readonly operator: string | null;
    /** Whether its look gives the cell a fill. */
    readonly fills: boolean;
    /** The rule as a person reads it, "red fill when value > 0.1". */
    readonly words: string;
  }[];
  readonly from: "main" | "x14";
  /** The words of its rules, one behind the other: "value > 0.1; colour scale". */
  readonly summary: string;
}
export interface Note {
  readonly at: CellAt;
  readonly author: string;
  /** When a threaded comment was made, as the file has it, "2027-04-03T09:00:00.00"; "" for a note, which has no date. */
  readonly date: string;
  readonly text: string;
  /** Of a note, the names that stand on lines of their own over what each wrote (sml/notes.ts); left out for none. */
  readonly heads?: readonly NoteHead[];
  readonly threaded: boolean;
  readonly part: PartName;
}
/** A writer's name over their words in a note, `Ann Teal:` as Excel writes it: where its line begins, and the words under it. */
export interface NoteHead {
  readonly author: string;
  readonly at: number;
  readonly from: number;
}

export type SheetArea = { readonly sheet: SheetKey; readonly range: Area };
export interface KeptPart {
  readonly part: PartName;
  readonly kind: KeptKind;
  /** The sheet whose relationships reach it. */
  readonly sheet: SheetKey | null;
  /** c:f series, xdr anchors, VML x:Row and x:Column, worksheetSource. */
  readonly reads: readonly SheetArea[];
  // Cells it draws on its host sheet: a pivot's <location ref>. ExcelPivotTableSample.xlsx in POI: pivotTable1.xml sits
  // on Tabelle2 at A3:D7 and reads Tabelle1!A1:C4, so a row inserted above it on Tabelle2 moves its cells and not its
  // location. Insert and delete check occupies as they check reads.
  readonly occupies: readonly SheetArea[];
  /** opaque: it may hold references the scanner cannot read. */
  readonly scan: "complete" | "opaque";
  /**
   * yes: a reference holder rewrites it; no: a structural edit next to it is refused; rows: a row change moves it
   * with its holders, and a column change next to it is refused (a query table that fills a table).
   */
  readonly shifts: "yes" | "rows" | "no";
  /** "chart on Rates, series Rates!$B$7:$B$10". */
  readonly description: string;
}
