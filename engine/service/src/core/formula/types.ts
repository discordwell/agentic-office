// What a formula reads. core/sml's FormulaInfo carries these. FormulaRef carries three fields the holders need: a
// structured reference's last column and its two combined items, a name's sheet, and a table of null for a table's
// own formula.
import type { Area, SheetKey } from "@agentic-office/types";

/** Offsets into the formula as the file holds it: [start, end). */
export type Span = readonly [number, number];
export type StructuredItem =
  | "data"
  | "headers"
  | "totals"
  | "all"
  | "this_row"
  | "headers_data"
  | "data_totals";
export type FormulaRef =
  | {
      readonly kind: "cell" | "range";
      /** null: the formula's own sheet. */
      readonly sheet: SheetKey | null;
      readonly range: Area;
      /** Whether each of top, left, bottom and right carries "$". */
      readonly absolute: readonly [boolean, boolean, boolean, boolean];
      readonly span: Span;
    }
  | {
      readonly kind: "whole_rows" | "whole_cols";
      readonly sheet: SheetKey | null;
      readonly first: number;
      readonly last: number;
      readonly span: Span;
    }
  | {
      readonly kind: "three_d";
      readonly sheets: readonly [SheetKey, SheetKey];
      readonly range: Area;
      readonly span: Span;
    }
  | {
      readonly kind: "structured";
      /** null: a table's own formula, [@Rate]. */
      readonly table: string | null;
      readonly column: string | null;
      /** The last column of [[Q1]:[Q4]]; null for one column or none. */
      readonly toColumn: string | null;
      readonly item: StructuredItem;
      readonly span: Span;
    }
  | {
      readonly kind: "name";
      /** Rates!Growth names a name scoped to Rates. */
      readonly sheet: SheetKey | null;
      readonly name: string;
      readonly span: Span;
    }
  /** [1]Rates!B2 and [1]!Growth: another workbook, kept as text and never shifted. */
  | { readonly kind: "external"; readonly book: number; readonly span: Span };
export type Volatility = "none" | "environment" | "indirect";
export interface FormulaReading {
  /** false: the tokenizer could not read it, or it names a sheet the workbook lacks. */
  readonly parsed: boolean;
  readonly refs: readonly FormulaRef[];
  /** Upper case, with no prefix, each once, in order of first use. */
  readonly functions: readonly string[];
  /** indirect wins over environment. An unparsed formula is indirect: no static graph knows its inputs. */
  readonly volatile: Volatility;
  /** What it reads beside its references' own cells; none for nearly every formula. */
  readonly beyond?: Beyond | undefined;
}
/** Cells a formula reads that no reference of it names, by the parts of its text that say which they are. */
export interface Beyond {
  /** Ranges whose ends are not two plain cells, First:Last, A1:Last or IF(A1,B1,B2):B9: all that lies between them. */
  readonly between: readonly Span[];
  /** SUMIF and AVERAGEIF add up as many cells from their last range's first one on as their first range has. */
  readonly sized: readonly { readonly from: Span; readonly like: Span }[];
  /** One of those ranges ends in what an IF gives, or in a range of its own, A1:B2:C3. */
  readonly nested: boolean;
}
/** Sheet names to keys, case-blind, as Excel compares them. */
export interface SheetNames {
  key(name: string): SheetKey | null;
}
