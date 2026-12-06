// A column's type is what its cells hold; a cell is that type's value or empty.
export const WORKBOOK_COLUMN_TYPES = ["text", "number", "boolean", "date", "datetime"] as const;
export type WorkbookColumnType = (typeof WORKBOOK_COLUMN_TYPES)[number];

export interface WorkbookColumn {
  readonly header: string;
  readonly type: WorkbookColumnType;
}

export type WorkbookCell =
  | { readonly type: "empty" }
  | { readonly type: "text"; readonly value: string }
  | { readonly type: "number"; readonly value: number }
  | { readonly type: "boolean"; readonly value: boolean }
  /** A calendar date, YYYY-MM-DD, with no time zone: a serial number under a date format in the file. */
  | { readonly type: "date"; readonly value: string }
  /** An ISO 8601 instant in UTC, YYYY-MM-DDTHH:MM:SSZ: a serial with a fraction under a date-time format. */
  | { readonly type: "datetime"; readonly value: string };

export interface WorkbookSheet {
  /** The tab's name. The writer trims it to Excel's 31 characters, replaces the characters Excel refuses, and
   * numbers a duplicate. */
  readonly name: string;
  readonly columns: readonly WorkbookColumn[];
  /** Each row in the columns' order; a short row's missing cells are empty. */
  readonly rows: readonly (readonly WorkbookCell[])[];
}
