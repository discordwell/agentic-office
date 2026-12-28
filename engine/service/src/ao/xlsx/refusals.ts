// Why a workbook save did not write a line, in the folder's words: what is there now and what to write instead, never
// the typed tools' words (an item of a call, a field, a tool to send). A code this table does not word keeps the
// engine's own plain facts, its calls and lists left out.
import type { RefusalReason } from "@agentic-office/contracts";
import { insteadOfSpill } from "./spill-forms.ts";

type Of<K extends RefusalReason["code"]> = Extract<RefusalReason, { readonly code: K }>;

const shown = (c: { readonly formula: string | null; readonly shown: string }): string =>
  c.formula === null ? `"${c.shown}"` : `${c.formula} (${c.shown})`;
// A save refuses a file that changed since the folder was laid out before it reads a line, so no line is refused for that.
const READ_AGAIN =
  "read the cell in the folder, laid out anew from the file, and write the line again";

/** What to write where a formula of ranges is one Excel works out over several cells, or a lookup ao does not write. */
const ARRAY_FORMS: Readonly<Record<string, string>> = {
  implicit_intersection:
    "reads a range where one value is taken, which gives one for each cell of it, and ao writes no formula that fills several cells: write one row's, as =B2*C2, on a line of all the rows, `D2:D9: =B2*C2`, or put a function round it that makes one value of them, as =SUM(B2:B9*C2:C9)",
  lookup_gives_several_cells:
    "has XLOOKUP give several cells, and ao writes no formula that spills: give it one column to return from, one formula a cell, or write INDEX in its place, as =INDEX(B2:D9,MATCH(F2,A2:A9,0),2) for the second column, with MATCH(G2,B1:D1,0) for that 2 where G2 holds the column's header",
  lookup_of_several_values:
    "looks up several values at once, and ao writes no formula that spills: look up one a cell, as =INDEX(B$2:B$9,MATCH(F2,A$2:A$9,0)) or =XLOOKUP(F2,A$2:A$9,B$2:B$9), down the rows",
  lookup_in_a_worked_out_list:
    'has XLOOKUP or XMATCH search or give from a list whose rows ao cannot count: name its cells, or give INDEX the list, as =INDEX(C2:C9,MATCH(1,INDEX((A2:A9="x")*(B2:B9="y"),0),0))',
  lookup_ranges_differ:
    "has XLOOKUP or XMATCH search more than one column, or give from a range not as long as the one it searches, for which Excel shows #VALUE!: search one column and give from one of the same rows, as =XLOOKUP(F2,A2:A9,C2:C9)",
};

/** What Excel does not read of a table's columns, by the form it is. */
const TABLE_FORMS: Readonly<Record<string, string>> = {
  column_of_no_table:
    "names a column with no table before it, which Excel reads in a table's own cells alone: write the table's name first, as Prices[Rate]",
  part_of_a_table:
    "names a part of a table in a form Excel does not read: a column is Prices[Rate], columns side by side Prices[[Rate]:[Total]], this row's Prices[@Rate]",
  table_in_a_rule:
    "names a table, which no colour rule of Excel takes: write its cells, as $C$2:$C$9",
  row_the_table_has_not:
    "reads this row of a table in a row the table has no data in, where Excel shows #VALUE!: write it in the table's rows or beside them, or name the cell it is to read",
};

/** What Excel's limits on a formula are, by the one it is past. */
const LIMITS: Readonly<Record<string, string>> = {
  too_many_characters: "is longer than the 8,192 characters Excel takes in a formula",
  too_many_levels: "has functions one inside the other more than the 64 deep Excel takes",
  too_many_arguments: "gives a function more than the 255 arguments Excel takes",
  too_long_a_text: "holds a text in quotes longer than the 255 characters Excel takes in a formula",
};

/** How a function whose arguments go two by two is written, what goes before the first two with them. */
const TESTED: Readonly<Record<string, string>> = {
  COUNTIF: "range, test",
  COUNTIFS: "range, test, range, test",
  SUMIF: "range, test, cells to sum",
  SUMIFS: "cells to sum, range, test, range, test",
  AVERAGEIF: "range, test, cells to average",
  AVERAGEIFS: "cells to average, range, test, range, test",
  MAXIFS: "cells to look in, range, test, range, test",
  MINIFS: "cells to look in, range, test, range, test",
  IFS: "condition, value, condition, value",
};

const noRange = (formula: string, a: NonNullable<Of<"formula_invalid">["argument"]>): string =>
  `${formula} gives ${a.of} ${a.given === "" ? "nothing" : a.given} as its argument ${a.number}, where a range of cells goes: write it as ${a.of}(${TESTED[a.of] ?? "range, test"})`;

const argumentsOf = (n: number): string => (n === 0 ? "none" : n === 1 ? "1 argument" : `${n} arguments`);

function miscounted(formula: string, c: NonNullable<Of<"formula_invalid">["count"]>): string {
  const gives = `${formula} gives ${c.of} ${c.sent === 0 ? "no argument" : argumentsOf(c.sent)}`;
  if (c.together !== null)
    return `${gives}, the last without the one that goes with it: write it as ${c.of}(${TESTED[c.of] ?? ""})`;
  const takes =
    c.most === null ? `at least ${argumentsOf(c.least)}` : c.most === c.least ? argumentsOf(c.least) : `${c.least} to ${c.most}`;
  return `${gives}, where it takes ${takes}`;
}

const start = (formula: string): string => (formula.length > 70 ? `${formula.slice(0, 67)}…` : formula);

function invalidFormula(r: Of<"formula_invalid">): string {
  if (r.argument !== undefined) return noRange(r.formula, r.argument);
  if (r.count !== undefined) return miscounted(r.formula, r.count);
  if (r.problem === "another_sheet")
    return `${r.formula} reads another sheet, which a colour rule written here cannot: bring the value into a cell of this sheet, =${r.formula.replace(/^=/u, "")} beside the rows, and test that cell`;
  const form = ARRAY_FORMS[r.problem] ?? TABLE_FORMS[r.problem];
  if (form !== undefined) return `${r.formula} ${form}`;
  const limit = LIMITS[r.problem];
  return limit === undefined
    ? `${r.formula} is no formula Excel reads (${r.problem.replaceAll("_", " ")} at character ${r.position})`
    : `${start(r.formula)} ${limit}: work parts of it out in cells of their own and read those`;
}

/** What cells inside a merge are, and which cell of it shows. */
export const underMerge = (range: string, merge: string, first: string): string =>
  `${range} ${range.includes(":") ? "covers part of" : "is under"} the merged cells ${merge}, which show only what ${first} holds`;

const WORDS: { readonly [K in RefusalReason["code"]]?: (r: Of<K>) => string } = {
  formula_invalid: invalidFormula,
  function_unknown: (r) =>
    `Excel has no function ${r.name}${r.nearest.length === 0 ? "" : `: did you mean ${r.nearest.join(", ")}`}`,
  name_unknown: (r) =>
    r.table === true && r.nearest.length === 0
      ? `the workbook has no table or name ${r.name} yet: \`table ${r.name}\` on the look line of its range in format.md makes one, in the same save too`
      : `the workbook has no table or name ${r.name}${r.nearest.length === 0 ? "" : `: did you mean ${r.nearest.join(", ")}`}; names.md lists them`,
  link_unknown: (r) =>
    r.why === "no_link"
      ? `${r.reads} is in a workbook this one has no link to${r.links.length === 0 ? "" : `; it has links to ${r.links.join(", ")}`}: write the value, or make the link in Excel`
      : `this workbook holds no value of ${r.reads}, so its formula could not be worked out: write the value, or make the formula in Excel with the other workbook open`,
  in_merged_cell: (r) =>
    `${underMerge(r.range, r.merge, r.topLeft)}: write it in ${r.topLeft}, or in a cell outside them`,
  read_only_cell: (r) =>
    r.why === "pivot" ? `${r.at} is a cell of a pivot table, which Excel works out from ${r.owner === r.at ? "the list it counts" : r.owner}: change that list, and leave the line as it was` : `${r.at} belongs to ${r.owner} (${r.why.replaceAll("_", " ")}), which ao does not write: leave the line as it was`,
  rich_text_cell: (r) =>
    `${r.at} holds text in ${r.runs} differently formatted parts, which ao does not edit: leave the line as it was`,
  protected_sheet: (r) =>
    r.free === undefined
      ? `the sheet ${r.sheet} is protected, and its owner left no cell open: ao writes nothing on it`
      : `the sheet ${r.sheet} is protected: only the values of the cells its owner left open are written, ${r.free.join(", ")}${(r.more ?? 0) > 0 ? ` and ${r.more ?? 0} more places` : ""}`,
  read_only_sheet: (r) =>
    `${r.sheet} is a ${r.kind.replace("sheet", " sheet")}, which ao does not edit`,
  circular_reference: (r) =>
    `${r.at} would read itself: ${r.cycle.join(" → ")}; write the formula so it reads other cells`,
  expected_value_mismatch: (r) =>
    `${r.at} holds ${shown(r.now)}, not the value the line was read against: ${READ_AGAIN}`,
  stale_cell: (r) =>
    r.by.kind === "your_op"
      ? `${r.at} holds ${shown(r.now)} now, as an earlier write of this save left it, and the line was read against the folder as laid out: save again to write it`
      : `${r.at} holds ${shown(r.now)}, not the value the line was read against: ${READ_AGAIN}`,
  fill_would_overwrite: (r) =>
    `the range holds other content, which a formula over it would replace: ${r.cells
      .slice(0, 5)
      .map((c) => `${c.at} ${shown(c)}`)
      .join(
        ", ",
      )}. Empty those cells first, or write the range line over cells that are empty or hold its formula`,
  would_break_references: (r) =>
    `formulas read the cells it would delete: ${r.readers
      .slice(0, 5)
      .map((x) => `${x.at} ${x.formula}`)
      .join(", ")}${r.more > 0 ? ` and ${r.more} more` : ""}. Change those formulas first`,
  would_split_array: (r) => `it would cut through the array formula over ${r.array}`,
  kept_part_refers: (r) =>
    r.kind === "pivot_table" && r.occupies.length > 0
      ? `it would go through the pivot table at ${r.occupies.join(" and ")}, which Excel refuses too: ${r.free === null ? "write past it" : `${r.free} and what is past it move nothing of it`}, or type the cells under the list with no row or column put in`
      : r.kind === "pivot_table" || r.kind === "pivot_cache"
        ? `a pivot table counts ${r.reads.join(" and ")}, and this would take its headings, all its rows or one of its columns: change what the pivot table counts in Excel first`
        : `${r.description}, and ao cannot move it${r.free === null ? "" : `: ${r.free} move none of the cells it reads`}`,
  formula_unparsed: (r) =>
    `ao cannot read the formula in ${r.cells.slice(0, 5).join(", ")}${r.cells.length > 5 ? ` and ${r.cells.length - 5} more` : ""}, which may name what this line moves or renames: write that formula anew and save, then this line`,
  three_d_reference: (r) =>
    `it would change what ${r.formulas.slice(0, 3).join(", ")}${r.formulas.length > 3 ? ` and ${r.formulas.length - 3} more` : ""} reads, the same cells of several sheets at once: write that formula with each sheet named, as =Jan!B2+Feb!B2+Mar!B2, and save, then this line`,
  sheet_name_invalid: (r) =>
    `"${r.name}" cannot name a sheet (${r.why.replaceAll("_", " ")}); "${r.free}" can`,
  last_visible_sheet: (r) => `${r.sheet} is the last sheet shown: a workbook shows at least one`,
  sheet_not_found: (r) =>
    `no sheet ${r.sheet}${r.candidates.length === 0 ? "" : `; the sheets are ${r.candidates.join(", ")}`}`,
  formula_column: (r) =>
    r.options[0].tool === "sheet.insert"
      ? `${r.at} is in the column ${r.column}, whose rows hold one formula (${r.formula} in the first), which a new row takes: write \`→\` for that cell on the new row's line, and give it a value or formula of its own on the row's line once the row is saved`
      : `${r.at} is in the column ${r.column}, whose rows hold one formula (${r.formula} in the first): write that formula there, or the cell's own on its line`,
  type_mismatch: (r) =>
    r.columnType === "codes"
      ? `column ${r.column} holds codes kept as text: write the value with a leading ', and the line gave ${r.sent}`
      : `column ${r.column} holds numbers, and the line gave ${r.sent}: write a number, or the text with a leading ' to keep it as text`,
  column_not_found: (r) =>
    `no column ${r.key}${r.headers.length === 0 ? "" : `; its headers are ${r.headers.slice(0, 12).join(", ")}${r.headers.length > 12 ? ` and ${r.headers.length - 12} more` : ""}`}`,
  duplicate_header: (r) =>
    `table ${r.table} already has a column "${r.header}": give the new one another header`,
  address_malformed: (r) =>
    `"${r.given}" is no address${r.didYouMean === null ? "" : `: did you mean ${r.didYouMean}`}`,
  limit_exceeded: (r) =>
    `it is too big for one save (${r.got} where at most ${r.max} go): save it in parts`,
  unsupported_in_v1: (r) =>
    r.capability === "dynamic_array_write"
      ? "ao writes no formula whose answer fills several cells (FILTER, SORT, UNIQUE, SEQUENCE), and none with LET or LAMBDA: write one formula a cell, with INDEX, SMALL or AGGREGATE, or put a function of one value round it, as =COUNTA(UNIQUE(A2:A9))"
      : `ao does not do this yet (${r.capability.replaceAll("_", " ")})`,
  // The tools' "expected" names their own fields and descriptions, which the folder does not show.
  invalid_input: (r) =>
    r.issues
      .map((i) =>
        i.path.endsWith(".expect")
          ? `${i.problem}: change the line the folder shows for it, in place of adding a second`
          : i.path.endsWith(".value")
            ? `${i.problem}: a leading ' keeps it as text`
          : /tool|field/iu.test(i.expected)
            ? i.problem
            : `${i.problem}; ${filterOff(i.expected)}`,
      )
      .join("; "),
};

/** The core's "take the filter on X off", as the folder does it: the filter's own line taken out. */
const filterOff = (expected: string): string =>
  expected.replace(
    /take the filter on (\S+) off first/u,
    "take the line `# filter buttons on $1` out of the sheet's file, which the same save may do",
  );

/** Whether it is refused for giving several values. */
const isSpill = (r: RefusalReason): boolean =>
  r.code === "unsupported_in_v1"
    ? r.capability === "dynamic_array_write"
    : r.code === "formula_invalid" && r.problem === "implicit_intersection";

/** The whole reason in the folder's words; `typed`: the formula it is of, and its cells. */
export function whyNot(r: RefusalReason, typed?: { readonly formula: string; readonly at: string }): string {
  const instead = isSpill(r) && typed !== undefined ? insteadOfSpill(typed.formula, typed.at) : null;
  if (instead !== null) {
    const which = r.code === "formula_invalid" ? `${r.formula} reads a range where one value is taken: ` : "";
    return `${which}its answer fills several cells, and ao writes a formula of one: ${instead}`;
  }
  const word = WORDS[r.code] as ((x: RefusalReason) => string) | undefined;
  if (word !== undefined) return word(r);
  const { code, ...facts } = r as { readonly code: string } & Record<string, unknown>;
  const told = Object.entries(facts).flatMap(([k, v]) =>
    typeof v === "string" || typeof v === "number" ? [`${k} ${String(v)}`] : [],
  );
  return [code.replaceAll("_", " "), ...told].join(", ");
}
