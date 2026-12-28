// The tokens of a formula: what the tokenizer gives and every rewrite reads.
/** A row or a column number, with its "$". */
export interface Corner {
  readonly n: number;
  readonly abs: boolean;
}
export interface CellText {
  readonly row: Corner;
  readonly col: Corner;
}
/** What a reference points at, after its prefix. An area keeps its corners in the order they were written. */
export type Target =
  | { readonly kind: "cell"; readonly a: CellText }
  | { readonly kind: "area"; readonly a: CellText; readonly b: CellText }
  | { readonly kind: "rows"; readonly a: Corner; readonly b: Corner }
  | { readonly kind: "cols"; readonly a: Corner; readonly b: Corner }
  | { readonly kind: "name"; readonly name: string }
  /** Sheet1!#REF!: a reference a delete already broke. */
  | { readonly kind: "error"; readonly raw: string }
  /** body: the brackets as written, "[[#This Row],[Rate]]". table: "" inside a table's own formula. */
  | { readonly kind: "structured"; readonly table: string; readonly body: string };
/** "[1]Rates!", "'FY 27'!", "Jan:Dec!", "[1]!". book is written with its brackets. */
export interface Prefix {
  readonly book: string | null;
  /** null: a name of the other book itself, [1]!Rate; "": the sheet of the cell that uses the name, !A1. */
  readonly first: string | null;
  /** The last sheet of a 3D reference. */
  readonly last: string | null;
  readonly quoted: boolean;
}
export type TokenKind =
  | "space"
  | "number"
  | "string"
  | "bool"
  | "error"
  | "op"
  | "open"
  | "close"
  | "comma"
  | "semicolon"
  | "brace_open"
  | "brace_close"
  | "func"
  | "ref";
export type Token =
  | {
      readonly kind: "ref";
      readonly start: number;
      readonly end: number;
      readonly prefix: Prefix | null;
      readonly target: Target;
    }
  /** A function's name as written, prefixes included. Its "(" is the next token. */
  | { readonly kind: "func"; readonly start: number; readonly end: number; readonly name: string }
  | {
      readonly kind: Exclude<TokenKind, "ref" | "func">;
      readonly start: number;
      readonly end: number;
    };
export interface Tokens {
  readonly text: string;
  readonly list: readonly Token[];
}
export type Tokenized =
  | { readonly ok: true; readonly tokens: Tokens }
  | { readonly ok: false; readonly at: number; readonly why: string };
