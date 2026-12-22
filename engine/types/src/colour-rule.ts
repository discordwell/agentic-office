// A colour rule of a worksheet, a conditional format, as a save makes one: what it asks of each cell and the look it gives.
/** A cell value rule's operator, as cfRule's operator attribute names it (ECMA-376 Part 1, 18.18.15). */
export type RuleOperator =
  | "lessThan"
  | "lessThanOrEqual"
  | "equal"
  | "notEqual"
  | "greaterThanOrEqual"
  | "greaterThan"
  | "between"
  | "notBetween";
/** What a colour rule asks of each cell. A formula has no "=" and is written for the first cell of its ranges. */
export type RuleTest =
  | { readonly test: "value"; readonly operator: RuleOperator; readonly formulas: readonly string[] }
  | { readonly test: "formula"; readonly formula: string }
  | {
      readonly test: "text";
      readonly how: "contains" | "not_contains" | "begins" | "ends";
      readonly text: string;
    }
  | {
      readonly test: "rank";
      readonly side: "top" | "bottom";
      readonly n: number;
      readonly percent: boolean;
    }
  | { readonly test: PlainTest };
/** The tests that take no value of their own. */
export type PlainTest =
  | "duplicate"
  | "unique"
  | "above_average"
  | "below_average"
  | "blank"
  | "not_blank"
  | "error"
  | "not_error";
/** The look a rule gives the cells that pass; colours six hex digits, null for the cell's own. */
export interface RuleLook {
  readonly fill: string | null;
  readonly color: string | null;
  readonly bold: boolean;
  readonly italic: boolean;
}
/** A colour rule a save makes: a look on the cells that pass a test, a colour scale (lowest first), or a data bar. */
export type NewRule =
  /** `dxf`: the look is one the workbook's rules have, by its index there. */
  | { readonly kind: "look"; readonly test: RuleTest; readonly look: RuleLook | { readonly dxf: number } }
  | { readonly kind: "scale"; readonly colors: readonly string[] }
  | { readonly kind: "bar"; readonly color: string };
