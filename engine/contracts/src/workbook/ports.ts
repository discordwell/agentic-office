// The reader and the writer: bytes and limits in, the sheets' names and a stream of records with each cell's shown
// text, typed value and address out; sheets in, fresh .xlsx bytes out.
import type { WorkbookCell, WorkbookColumnType, WorkbookSheet } from "./sheet.ts";

export interface WorkbookLimits {
  /** The file's bytes, and the inflated size of its parts together. */
  readonly maxBytes: number;
  /** Data rows a sheet may hold, the header aside. */
  readonly maxRows: number;
  /** Columns a sheet's used range may span. */
  readonly maxColumns: number;
}

export type WorkbookRefusal = {
  readonly refused:
    /** Not a zip, a part missing or malformed: the package layer's other refusals. */
    | "damaged"
    /** An OLE2 container with an EncryptionInfo stream. */
    | "encrypted"
    /** .xls or .xlsb. */
    | "binary_workbook"
    /** A package whose main part is not a workbook: a .docx, a .pptx. */
    | "not_a_workbook"
    | "too_large"
    | "too_many_rows"
    | "too_many_columns";
  readonly detail: string;
};

/** Where a cell came from: the sheet's name and the cell's A1 address, "B7". */
export interface WorkbookAddress {
  readonly sheet: string;
  readonly cell: string;
}

export interface WorkbookReadCell {
  readonly at: WorkbookAddress;
  /** The text Excel shows: the value under the cell's number format; "" for an empty cell. */
  readonly shown: string;
  /** A formula cell's cached value; empty when the file holds none. */
  readonly value: WorkbookCell;
}

export interface WorkbookRecord {
  /** The sheet's row number, 1-based. */
  readonly row: number;
  /** One per column of the sheet's used range, left to right. */
  readonly cells: readonly WorkbookReadCell[];
}

export interface WorkbookSheetInfo {
  readonly name: string;
  readonly hidden: boolean;
  /** Rows that hold a value, and the used range's width; 0 for an empty sheet. */
  readonly rows: number;
  readonly columns: number;
  /** Each used column's type from its cells below the first row: one kind gives that type, a mix gives text. */
  readonly types: readonly WorkbookColumnType[];
}

export interface WorkbookOpened {
  /** The worksheets in tab order; chart and macro sheets hold no cells and are left out. */
  readonly sheets: readonly WorkbookSheetInfo[];
  /** The rows that hold a value, in order. A sheet with more data rows than limits.maxRows refuses. */
  records(sheet: string): Iterable<WorkbookRecord> | WorkbookRefusal;
}

export interface WorkbookReader {
  open(bytes: Uint8Array, limits: WorkbookLimits): WorkbookOpened | WorkbookRefusal;
}

export type WorkbookWritten =
  | { readonly ok: true; readonly bytes: Uint8Array }
  | { readonly ok: false; readonly refusal: WorkbookRefusal };

export interface WorkbookWriter {
  /** A fresh .xlsx: a header row in bold, frozen, typed cells, column widths from the content. */
  write(sheets: readonly WorkbookSheet[]): WorkbookWritten;
}
