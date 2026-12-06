// What a formula is read against: its host sheet and cell, and the workbook's names and tables.
import type { Area, CellAddress } from "../reader/model.ts";

export interface TableDef {
  readonly name: string;
  readonly sheet: string;
  readonly area: Area;
  readonly headerRows: number;
  readonly totalsRows: number;
  readonly columns: readonly string[];
}
export interface NameDef {
  readonly name: string;
  /** The sheet a local name belongs to, or null for a workbook name. */
  readonly scope: string | null;
  readonly formula: string;
}
export interface Context {
  readonly sheet: string;
  /** The host cell, for `#This Row`. */
  readonly at?: CellAddress;
  readonly names?: readonly NameDef[];
  readonly tables?: readonly TableDef[];
}
