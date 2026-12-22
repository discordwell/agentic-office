// The workbook coverage table, as COVERAGE is for Word: one row per construct, what the view shows, and the refusal a
// write that would change it gets. A construct is added only with its row and its refusal code.
import type { RefusalCode } from "../codes.ts";
import { KEPT_KINDS, type KeptKind } from "./model-values.ts";

export type SheetCoverageLevel =
  | "shown_editable"
  | "shown_read_only"
  | "listed_kept"
  | "counted_only";
export interface SheetCoverageRow {
  readonly construct: string;
  readonly level: SheetCoverageLevel;
  readonly refusal: RefusalCode;
  readonly note: string;
}

const row = (
  construct: string,
  level: SheetCoverageLevel,
  refusal: RefusalCode,
  note: string,
): SheetCoverageRow => ({ construct, level, refusal, note });

/** What a structural edit does next to each kept kind: shifted by a holder, or refused. */
const KEPT_NOTES: { readonly [K in KeptKind]: string } = {
  drawing: "Anchors shifted by editAs: twoCell moves and sizes, oneCell moves, absolute stays",
  chart: "Series and title references shifted and renamed; cached points left for Excel",
  image: "Kept as bytes; its drawing anchor is shifted",
  vml: "Legacy note anchors shifted",
  threaded_comments: "Cell references shifted",
  comments: "Cell references shifted; a note on a deleted cell goes with it",
  pivot_table: "Kept; a structural edit that moves what it reads or occupies is refused",
  pivot_cache: "Kept; a structural edit that moves its source is refused",
  slicer: "Kept; a structural edit next to it is refused",
  timeline: "Kept; a structural edit next to it is refused",
  query_table:
    "Kept; one that fills a table moves with the table's rows and its name follows, and a column change next to it is refused; any other refuses a structural edit next to it",
  connections: "Kept as bytes",
  external_link: "Kept as bytes; its formulas are kept as text and never shifted",
  vba: "vbaProject.bin kept as raw bytes and never run",
  control: "Kept; a structural edit next to it is refused",
  ole: "Kept; a structural edit next to it is refused",
  custom_xml: "Kept as bytes",
  rich_value: "Kept; a write into a rich-value cell is refused",
  printer_settings: "Kept as bytes",
  calc_chain: "Kept while formula cells stay where they are, else dropped and noted",
  cell_metadata: "xl/metadata.xml kept as bytes; a cell keeps its cm and vm",
  theme: "Kept as bytes",
  doc_props: "Changed only by sheet operations",
  other: "Kept as bytes; opaque, so a structural edit on its sheet is refused",
};

export const SHEET_COVERAGE: readonly SheetCoverageRow[] = [
  row(
    "cell.constant",
    "shown_editable",
    "expected_value_mismatch",
    "Value under its number format; overwritten with expect",
  ),
  row(
    "cell.formula",
    "shown_editable",
    "formula_invalid",
    "Its value in a row line, its formula once in its column's line",
  ),
  row(
    "cell.empty",
    "shown_editable",
    "fill_would_overwrite",
    "Not printed; a write needs no expect",
  ),
  row(
    "cell.merged",
    "shown_editable",
    "in_merged_cell",
    "The top-left cell carries the value; an inner cell is repaired to it",
  ),
  row(
    "cell.codes",
    "shown_editable",
    "type_mismatch",
    "Text of digits with leading zeros stays text",
  ),
  row(
    "style.class",
    "shown_editable",
    "style_not_found",
    "Printed once per result as S and a number",
  ),
  row("sheet.worksheet", "shown_editable", "sheet_not_found", "Its used range, state and regions"),
  row(
    "sheet.hidden",
    "shown_editable",
    "last_visible_sheet",
    "Printed in the header with its cell count",
  ),
  row(
    "name.defined",
    "shown_editable",
    "name_unknown",
    "Shown as read with the value it shows; rewritten by structural edits, never written",
  ),
  row(
    "region.detected",
    "shown_editable",
    "column_not_found",
    "Header row, data rows, total row and one line per column",
  ),
  row("region.excel_table", "shown_editable", "duplicate_header", "As its table part says"),
  row(
    "rule.conditional",
    "shown_editable",
    "would_break_references",
    "Summarised on its column's line; rewritten, never written",
  ),
  row(
    "rule.validation",
    "shown_editable",
    "would_break_references",
    "A list's source on its column's line; each rule on a line under its sheet's, a list with its values; a write it does not take is noted; rewritten, never written",
  ),
  row(
    "cell.spill_anchor",
    "shown_read_only",
    "read_only_cell",
    "A dynamic array over more than one cell",
  ),
  row("cell.spill_member", "shown_read_only", "read_only_cell", "Holds only a cached result"),
  row(
    "cell.array_master",
    "shown_read_only",
    "read_only_cell",
    "A legacy array over more than one cell",
  ),
  row("cell.array_member", "shown_read_only", "read_only_cell", "Holds only a cached result"),
  row("cell.data_table", "shown_read_only", "read_only_cell", "Its formula is never rewritten"),
  row("cell.table_header", "shown_editable", "duplicate_header", "Typed over, it renames its column"),
  row("cell.pivot", "shown_read_only", "read_only_cell", "A pivot table's output"),
  row("cell.rich_text", "shown_read_only", "rich_text_cell", "Read as text; never flattened"),
  row("sheet.chartsheet", "shown_read_only", "read_only_sheet", "Listed in the map"),
  row("sheet.macrosheet", "shown_read_only", "read_only_sheet", "Listed in the map"),
  row("sheet.protected", "shown_read_only", "protected_sheet", "Read; every write refused"),
  row(
    "file.strict",
    "shown_read_only",
    "unsupported_in_v1",
    "Strict OOXML read and shown; writes refused (strict_write)",
  ),
  row(
    "formula.unparsed",
    "shown_read_only",
    "formula_unparsed",
    "Shown as stored; a structural edit that could move what it reads is refused",
  ),
  ...KEPT_KINDS.map((k) => row(`kept.${k}`, "listed_kept", "kept_part_refers", KEPT_NOTES[k])),
  row(
    "rich_text.runs",
    "counted_only",
    "rich_text_cell",
    "Counted on the cell; an edit inside its runs is refused, never flattened",
  ),
  row(
    "shared_workbook.log",
    "counted_only",
    "unsupported_in_v1",
    "The legacy shared-workbook revision log, kept as bytes",
  ),
];
