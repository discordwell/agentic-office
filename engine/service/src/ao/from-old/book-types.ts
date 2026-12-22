// What stands in a workbook, counted the same way in an old one and in the one made from it.
import type { CellValue } from "@agentic-office/contracts";

/** A cell that shows a value; a text of no letters is none. */
export interface BookCell {
  readonly value: CellValue;
  /** The formula that works it out, "" where a reader knows only that there is one, null where there is none. */
  readonly formula: string | null;
}

export interface BookSheet {
  readonly name: string;
  readonly hidden: boolean;
  /** By place, "6,2" the second cell of the sixth row, both from 1. */
  readonly cells: ReadonlyMap<string, BookCell>;
  /** Each note's text by the cell it stands on. */
  readonly notes: ReadonlyMap<string, string>;
  /** The places of formulas that read the clock or draw a number by chance, where a reader reads the formulas' text. */
  readonly clock: ReadonlySet<string>;
}

export interface BookStands {
  readonly sheets: readonly BookSheet[];
  /** Days are counted from 1904 where true, else from 1900. */
  readonly from1904: boolean;
  readonly pictures: number;
  readonly charts: number;
  /** The words of its text boxes and shapes. */
  readonly boxes: readonly string[];
  /** The names a person gave to cells, in small letters. */
  readonly names: readonly string[];
  /** Pictures it only links, and other files whose cells its formulas read. */
  readonly linked: number;
  readonly others: number;
  readonly macros: boolean;
}

/** A name of the program's own, which a program that does not know it writes as a person's: "_xlnm.Print_Titles". */
export const isOwnName = (name: string): boolean => /^_xl/iu.test(name);
export const place = (row: number, col: number): string => `${row},${col}`;
