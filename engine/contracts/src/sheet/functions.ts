// FUNCTION_CATALOG: every Excel function name, the prefix the file needs, whether it is array-capable, each
// argument's kind, whether IronCalc 0.9.1 computes it, and the features a recalculation may get wrong. Data only:
// core/formula/prefixes.ts adds and strips prefixes from it, and the write path refuses by it.
import { ROWS_A } from "./function-rows-a.ts";
import { ROWS_B } from "./function-rows-b.ts";

/**
 * Excel's parameter class. value: a legacy formula intersects a range of more than one cell there. array: the
 * reference or array class, which takes a range whole.
 */
export type ArgKind = "value" | "array";
export interface FunctionArg {
  readonly kind: ArgKind;
  readonly optional: boolean;
}
export interface FunctionEntry {
  readonly name: string;
  /** In the file. FILTER and SORT carry both; four functions added after Excel 2007 carry none, as NETWORKDAYS.INTL. */
  readonly prefix: "_xlfn." | "_xlfn._xlws." | null;
  /** IronCalc 0.9.1 computes it: its Function enum names it. */
  readonly engine: boolean;
  /** A dynamic-array function: a new formula with it is unsupported_in_v1, capability dynamic_array_write. */
  readonly arrayCapable: boolean;
  /** Its result is an array, so at the top of a formula with no cm it is implicitly intersected. */
  readonly result: "value" | "array";
  /** environment: Excel computes it from its own clock or state. indirect: no static graph knows its inputs. */
  readonly volatile: "none" | "environment" | "indirect";
  readonly args: readonly FunctionArg[];
  /** args[from] to args[from + size - 1] repeat as a group to the end of the call: SUMIFS's criteria pairs are 3, 2. */
  readonly repeat: { readonly from: number; readonly size: number } | null;
}
/** The features where a recalculation may disagree with Excel's, and two of Excel's own environment. */
export type RiskyFeature =
  | "three_d_reference"
  | "external_link"
  | "legacy_array"
  | "structured_reference_escape"
  | "text_custom_format"
  | "union_or_intersection"
  | "date_before_1900_03_01"
  | "circular_under_iteration"
  | "environment_function"
  | "precision_as_displayed"
  | "range_as_one_value"
  | "range_from_if";
export interface FunctionCatalog {
  /** By upper-case name, with no prefix. */
  readonly functions: ReadonlyMap<string, FunctionEntry>;
  readonly arrayCapable: ReadonlySet<string>;
  readonly riskyFeatures: readonly { readonly feature: RiskyFeature; readonly what: string }[];
  readonly engine: { readonly name: string; readonly version: string };
}

const PREFIX = { "": null, f: "_xlfn.", w: "_xlfn._xlws." } as const;

/** "a a v (a v)*": v a value, a an array, ? optional; the group in parentheses, or the one argument before *, repeats. */
function argsOf(codes: string): Pick<FunctionEntry, "args" | "repeat"> {
  const tokens = codes === "" ? [] : codes.split(" ");
  const open = tokens.findIndex((t) => t.startsWith("("));
  const from = open >= 0 ? open : tokens.at(-1)?.endsWith("*") === true ? tokens.length - 1 : -1;
  const args = tokens.map((t, i): FunctionArg => {
    const kind: ArgKind = t.replace("(", "").startsWith("a") ? "array" : "value";
    return { kind, optional: t.includes("?") || (from >= 0 && i >= from) };
  });
  return { args, repeat: from < 0 ? null : { from, size: tokens.length - from } };
}

function entryOf(row: string): FunctionEntry {
  const [name = "", prefix = "", flags = "", args = ""] = row.split("|");
  return {
    name,
    prefix: PREFIX[prefix as keyof typeof PREFIX],
    engine: flags.includes("e"),
    arrayCapable: flags.includes("d"),
    result: flags.includes("r") ? "array" : "value",
    volatile: flags.includes("n") ? "environment" : flags.includes("i") ? "indirect" : "none",
    ...argsOf(args),
  };
}

const ENTRIES = [...ROWS_A, ...ROWS_B].map(entryOf);

export const FUNCTION_CATALOG: FunctionCatalog = {
  functions: new Map(ENTRIES.map((e) => [e.name, e])),
  arrayCapable: new Set(ENTRIES.filter((e) => e.arrayCapable).map((e) => e.name)),
  riskyFeatures: [
    { feature: "three_d_reference", what: "a reference across sheets, such as Jan:Dec!B2" },
    { feature: "external_link", what: "a reference into another workbook, such as [1]Rates!B2" },
    { feature: "legacy_array", what: "a legacy array formula entered over a range" },
    {
      feature: "structured_reference_escape",
      what: "a structured reference whose column name holds an escape",
    },
    { feature: "text_custom_format", what: "TEXT with a custom format code" },
    {
      feature: "union_or_intersection",
      what: "the union operator (a comma inside parentheses) or the intersection operator (a space)",
    },
    {
      feature: "date_before_1900_03_01",
      what: "a date before 1900-03-01, where Excel counts 29 February 1900",
    },
    {
      feature: "circular_under_iteration",
      what: "a circular reference in a workbook that calculates iteratively",
    },
    {
      feature: "environment_function",
      what: "CELL or INFO, whose values describe Excel's own environment",
    },
    {
      feature: "precision_as_displayed",
      what: 'every formula of a workbook with calcPr fullPrecision="0"',
    },
    {
      feature: "range_as_one_value",
      what: "LOOKUP over a list the formula works out, whose errors Excel passes over and the engine does not",
    },
    {
      feature: "range_from_if",
      what: "IF whose result is a range given whole to a function that takes one, which the engine works out as one cell",
    },
  ],
  engine: { name: "IronCalc", version: "0.9.1" },
};

/** The kind of the argument at `index` (0-based), or null past the last one the function takes. */
export function argKind(entry: FunctionEntry, index: number): ArgKind | null {
  const fixed = entry.args[index];
  if (fixed !== undefined) return fixed.kind;
  const group = entry.repeat;
  if (group === null) return null;
  return entry.args[group.from + ((index - group.from) % group.size)]?.kind ?? null;
}
