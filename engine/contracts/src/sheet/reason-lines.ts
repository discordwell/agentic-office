// What a workbook refusal says: the code, what is there now, and every option as data. results/reason.ts spreads
// these into its table, so each code renders through the one refusal renderer.
import type { Capability } from "../refusal-fields.ts";
import { drop, keep, type Line } from "../results/text.ts";
import type { ShownCell } from "./projection.ts";
import type { SheetRefusal } from "./refusal.ts";

type Of<K extends SheetRefusal["code"]> = Extract<SheetRefusal, { readonly code: K }>;
export type SheetCapability =
  | "dynamic_array_write"
  | "strict_write"
  | "rich_text_write"
  | "rules_write"
  | "sort"
  | "copy_sheet"
  | "kept_part_rewrite";

export const SHEET_CAPABILITIES: { readonly [K in SheetCapability & Capability]: string } = {
  dynamic_array_write: "writing a new dynamic-array formula",
  strict_write: "writing a Strict OOXML workbook",
  rich_text_write: "editing inside a cell with rich text",
  rules_write: "writing conditional formats, validation rules, defined names or comments",
  sort: "sorting",
  copy_sheet: "copying a sheet",
  kept_part_rewrite: "moving what a pivot table, slicer, query table or embedded object reads",
};

const shown = (c: ShownCell): string =>
  c.formula === null ? c.shown : `${c.formula} (${c.shown})`;
const quoted = (xs: readonly string[]): string => xs.map((x) => `"${x}"`).join(", ");
const list = (label: string, xs: readonly string[]): Line[] =>
  xs.length === 0 ? [] : [keep(`${label}: ${xs.join(", ")}`)];
const row = (label: string | null): string => (label === null ? "" : ` (row "${label}")`);

export const SHEET_LINES: { readonly [K in SheetRefusal["code"]]: (r: Of<K>) => Line[] } = {
  // A call that names no sheet in a workbook of two or more worksheets is refused with sheet "".
  sheet_not_found: (r) =>
    r.sheet === ""
      ? [
          keep(
            `sheet_not_found: the call names no sheet, and this workbook has ${r.candidates.length} worksheets: send \`sheet\`, one of ${quoted(r.candidates)}.`,
          ),
        ]
      : [
          keep(`sheet_not_found: no sheet "${r.sheet}" in this workbook.`),
          ...list(
            "worksheets",
            r.candidates.map((c) => `"${c}"`),
          ),
        ],
  address_malformed: (r) => [
    keep(
      `address_malformed: "${r.given}" is not an address (${r.why === "syntax" ? "its form" : "beyond the sheet"}).`,
    ),
    ...(r.didYouMean === null ? [] : [keep(`did you mean: ${r.didYouMean}`)]),
  ],
  // An expect left out reaches here as null, as one that expects an empty cell does.
  expected_value_mismatch: (r) => [
    keep(
      r.expect === null
        ? `expected_value_mismatch: ${r.at} holds ${shown(r.now)}${row(r.label)}; a write over a cell that is not empty needs expect, the value or formula you read there.`
        : `expected_value_mismatch: ${r.at} holds ${shown(r.now)}${row(r.label)}, not ${JSON.stringify(r.expect)}.`,
    ),
    ...r.holders.map((h) =>
      keep(`${JSON.stringify(r.expect)} is in ${h.at}${row(h.label)}, in the same column.`),
    ),
  ],
  address_shifted: (r) => [
    keep(
      `address_shifted: ${r.at} was named at base ${r.base}, and rows or columns moved before draft ${r.current}.`,
    ),
    ...r.readings.map((x) => keep(`  ${x.at} holds ${shown(x.holds)}`)),
    keep("the core cannot tell which cell you meant."),
  ],
  stale_cell: (r) => [
    keep(
      `stale_cell: ${r.at} changed after base ${r.base} (${r.by.kind === "your_op" ? `your op ${r.by.op}` : `${r.by.actor.author}'s change`}); it holds ${shown(r.now)} in draft ${r.current}.`,
    ),
  ],
  target_deleted: (r) => [
    keep(`target_deleted: op ${r.byOp} deleted ${r.at} in draft ${r.inDraft}.`),
  ],
  formula_column: (r) => [
    keep(
      `formula_column: ${r.at} is in column ${r.column}, which holds ${r.formula}. A typed value would not follow its row.`,
    ),
  ],
  type_mismatch: (r) => [
    keep(
      `type_mismatch: ${r.at} is in column ${r.column}, which holds ${r.columnType === "codes" ? "codes kept as text" : "numbers"}; you sent ${r.sent}.`,
    ),
  ],
  formula_invalid: (r) => [
    keep(
      `formula_invalid: ${r.formula} at ${r.at} cannot be written: ${r.problem.replaceAll("_", " ")} at position ${r.position}.`,
    ),
    ...(r.argument === undefined
      ? []
      : [keep(`Argument ${r.argument.number} of ${r.argument.of}, ${r.argument.given || "left out"}, is no range of cells.`)]),
    ...(r.count === undefined
      ? []
      : [
          keep(
            `${r.count.of} is sent ${r.count.sent} arguments and takes ${r.count.least}${r.count.most === null ? " or more" : r.count.most === r.count.least ? "" : ` to ${r.count.most}`}${r.count.together === null ? "" : `, the further ones ${r.count.together} together`}.`,
          ),
        ]),
    ...(r.problem === "implicit_intersection"
      ? [
          keep(
            "There a range stands where one value is taken, so Excel reads one cell of it; these tools write no array (Ctrl+Shift+Enter) formula. SUMPRODUCT takes ranges whole, or compute the rows in a helper column.",
          ),
        ]
      : []),
  ],
  function_unknown: (r) => [
    keep(`function_unknown: Excel has no function ${r.name} (${r.at}).`),
    ...list("nearest", r.nearest),
  ],
  link_unknown: (r) => [
    keep(`link_unknown: ${r.reads} in ${r.at}: ${r.why === "no_link" ? "the workbook has no link to that file" : "the workbook holds no value of that cell"}.`),
    ...list("links", r.links),
  ],
  name_unknown: (r) => [
    keep(`name_unknown: the workbook has no table or name ${r.name} (${r.at}).`),
    ...list("nearest", r.nearest),
  ],
  formula_unparsed: (r) => [
    keep(
      `formula_unparsed: item ${r.op + 1} would move cells that formulas the tools cannot read may refer to.`,
    ),
    drop(`formulas: ${r.cells.join(", ")}`, 3),
  ],
  read_only_cell: (r) => [
    keep(
      `read_only_cell: ${r.at} belongs to ${r.owner} (${r.why.replaceAll("_", " ")}), which this version does not write.`,
    ),
  ],
  rich_text_cell: (r) => [
    keep(
      `rich_text_cell: ${r.at} holds rich text in ${r.runs} runs, which this version does not edit.`,
    ),
  ],
  in_merged_cell: (r) => [
    keep(
      `in_merged_cell: ${r.range} covers part of the merged range ${r.merge}; its value is in ${r.topLeft}.`,
    ),
  ],
  circular_reference: (r) => [
    keep(`circular_reference: ${r.at} would read itself: ${r.cycle.join(" → ")}.`),
  ],
  protected_sheet: (r) => [keep(`protected_sheet: sheet "${r.sheet}" is protected.`), ...list("its owner left open", r.free ?? [])],
  read_only_sheet: (r) => [
    keep(
      `read_only_sheet: "${r.sheet}" is a ${r.kind.replace("sheet", " sheet")}, which this version does not edit.`,
    ),
  ],
  kept_part_refers: (r) => [
    keep(`kept_part_refers: ${r.description}, and this version cannot move it.`),
    ...list("it reads", r.reads),
    ...list("it sits on", r.occupies),
    ...(r.free === null ? [] : [keep(`${r.free} move none of the cells it reads.`)]),
  ],
  would_break_references: (r) => [
    keep(`would_break_references: item ${r.op + 1} would leave references to deleted cells.`),
    ...r.readers.map((x) => keep(`  ${x.at}${row(x.label)} ${x.formula} reads ${x.reads}`)),
    ...(r.more > 0 ? [keep(`  and ${r.more} more`)] : []),
  ],
  would_split_array: (r) => [
    keep(`would_split_array: item ${r.op + 1} would cut through the array ${r.array}.`),
  ],
  three_d_reference: (r) => [
    keep(`three_d_reference: item ${r.op + 1} would change the sheets a 3D reference spans.`),
    drop(`formulas: ${r.formulas.join(", ")}`, 3),
  ],
  column_not_found: (r) => [
    keep(`column_not_found: no column "${r.key}" in the region.`),
    ...list(
      "headers",
      r.headers.map((h) => `"${h}"`),
    ),
  ],
  sheet_name_invalid: (r) => [
    keep(
      `sheet_name_invalid: "${r.name}" cannot name a sheet (${r.why.replace("_", " ")}); "${r.free}" can.`,
    ),
  ],
  duplicate_header: (r) => [
    keep(`duplicate_header: table ${r.table} already has a column "${r.header}".`),
    keep(`its columns: ${quoted(r.names)}`),
  ],
  last_visible_sheet: (r) => [keep(`last_visible_sheet: "${r.sheet}" is the last visible sheet.`)],
  fill_would_overwrite: (r) => [
    keep(
      `fill_would_overwrite: the range holds content that is neither empty, the formula, nor a departure.`,
    ),
    ...r.cells.map((c) => keep(`  ${c.at} holds ${shown(c)}`)),
  ],
  ambiguous_label: (r) => [
    keep(`ambiguous_label: the ${r.axis} label "${r.label}" matches ${r.matches.length} cells.`),
    ...r.matches.map((m) => keep(`  ${m.at}: ${m.row}`)),
  ],
  label_not_found: (r) => [
    keep(`label_not_found: no ${r.axis} is labelled "${r.label}".`),
    ...r.closest.map((c) => keep(`  closest: ${c.at} "${c.text}"`)),
  ],
};
