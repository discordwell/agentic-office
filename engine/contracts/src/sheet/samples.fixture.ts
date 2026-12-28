// One drawn reason of each workbook refusal code, for the renderers' properties (results/samples.fixture.ts).
import type { DraftRev, OpId, PartName, StyleClassId, ToolActor } from "@agentic-office/types";
import type { CorrectedCall } from "@agentic-office/tools";
import type { ShownCell } from "./projection.ts";
import type { SheetRefusal } from "./refusal.ts";

type Rnd = () => number;
type Table = { readonly [K in SheetRefusal["code"]]: () => Extract<SheetRefusal, { code: K }> };

const CELLS = ["D6", "D7", "F87", "B140", "E212"] as const;
const pick = <T>(rnd: Rnd, xs: readonly T[]): T => xs[Math.floor(rnd() * xs.length)] as T;

function cell(rnd: Rnd): ShownCell {
  const at = pick(rnd, CELLS);
  return {
    at,
    shown: pick(rnd, ["$91,500", "4.2%", "Storm", ""] as const),
    raw: "91500",
    formula: pick(rnd, [null, "=D6-C6"] as const),
    numberFormat: "$#,##0",
    style: "S3" as StyleClassId,
    merge: null,
    names: [],
    flags: [],
  };
}

function call(rnd: Rnd): CorrectedCall {
  return {
    tool: "sheet.set",
    input: {
      base: 0,
      sheet: "Lines",
      cells: [{ at: pick(rnd, CELLS), expect: 91500, value: 95000 }],
    },
  };
}

export function sheetReasons(rnd: Rnd): Table {
  const at = pick(rnd, CELLS);
  const draft = (n: number): DraftRev => n as DraftRev;
  const op = (n: number): OpId => n as OpId;
  const actor: ToolActor = { principal: "p", kind: "person", author: "Jane Doe" };
  return {
    sheet_not_found: () => ({
      code: "sheet_not_found",
      sheet: "Line",
      candidates: ["Lines", "Rates"],
    }),
    address_malformed: () => ({
      code: "address_malformed",
      given: "6D",
      why: "syntax",
      didYouMean: "D6",
    }),
    expected_value_mismatch: () => ({
      code: "expected_value_mismatch",
      at: `Lines!${at}`,
      expect: 91500,
      now: cell(rnd),
      label: pick(rnd, [null, "Main breaks, emergency"] as const),
      header: "FY27 request",
      holders: [{ at: "D6", label: "Hydrant flushing" }],
    }),
    address_shifted: () => ({
      code: "address_shifted",
      at: "Lines!D151",
      base: draft(1),
      current: draft(3),
      readings: [
        { at: "D152", holds: cell(rnd), call: call(rnd) },
        { at: "D151", holds: cell(rnd), call: call(rnd) },
      ],
    }),
    stale_cell: () => ({
      code: "stale_cell",
      at,
      base: draft(0),
      current: draft(2),
      now: cell(rnd),
      by: pick(rnd, [
        { kind: "your_op", op: op(1) },
        { kind: "person", actor },
      ] as const),
    }),
    target_deleted: () => ({ code: "target_deleted", at, byOp: op(2), inDraft: draft(2) }),
    formula_column: () => ({
      code: "formula_column",
      at: "Lines!F87",
      column: 'F "Change %"',
      formula: '=IF(C5=0,"",E5/C5)',
      options: [call(rnd), call(rnd)],
    }),
    type_mismatch: () => ({
      code: "type_mismatch",
      at,
      column: "A",
      columnType: pick(rnd, ["number", "codes"] as const),
      sent: "00123",
      options: [call(rnd)],
    }),
    formula_invalid: () => ({
      code: "formula_invalid",
      at,
      formula: '=SUM(IF(A5:A211="Storm",D5:D211))',
      position: 8,
      problem: "implicit_intersection",
    }),
    function_unknown: () => ({ code: "function_unknown", at, name: "SUMM", nearest: ["SUM"] }),
    link_unknown: () => ({ code: "link_unknown", at, reads: "[Rates.xlsx]Rates!B2", why: "no_link", links: ["Dues.xlsx"] }),
    name_unknown: () => ({ code: "name_unknown", at, name: "BaseFe", nearest: ["BaseFee"] }),
    formula_unparsed: () => ({ code: "formula_unparsed", op: 0, cells: ["Lines!H3"] }),
    read_only_cell: () => ({ code: "read_only_cell", at, why: "spill", owner: "C2:C9" }),
    rich_text_cell: () => ({ code: "rich_text_cell", at, runs: 3 }),
    in_merged_cell: () => ({
      code: "in_merged_cell",
      range: "B1:C1",
      merge: "A1:F1",
      topLeft: "A1",
    }),
    circular_reference: () => ({ code: "circular_reference", at, cycle: ["D6", "E6", "D6"] }),
    protected_sheet: () => ({ code: "protected_sheet", sheet: "Rates" }),
    read_only_sheet: () => ({ code: "read_only_sheet", sheet: "Chart1", kind: "chartsheet" }),
    kept_part_refers: () => ({
      code: "kept_part_refers",
      op: 0,
      part: "/xl/pivotTables/pivotTable1.xml" as PartName,
      kind: "pivot_table",
      description:
        'the pivot table "By fund" on sheet "Pivot" takes its data from Lines!$A$4:$F$211',
      reads: ["Lines!$A$4:$F$211"],
      occupies: [],
      free: pick(rnd, [null, "rows below 213"] as const),
    }),
    would_break_references: () => ({
      code: "would_break_references",
      op: 0,
      readers: [{ at: "Summary!B4", formula: "=Lines!D140", reads: "Lines!D140", label: null }],
      more: pick(rnd, [0, 3] as const),
    }),
    would_split_array: () => ({ code: "would_split_array", op: 0, array: "C2:C9" }),
    three_d_reference: () => ({ code: "three_d_reference", op: 0, formulas: ["=SUM(Jan:Dec!B2)"] }),
    column_not_found: () => ({ code: "column_not_found", key: "FY27", headers: ["FY27 request"] }),
    sheet_name_invalid: () => ({
      code: "sheet_name_invalid",
      name: "Lines",
      why: "taken",
      free: "Lines (2)",
    }),
    duplicate_header: () => ({
      code: "duplicate_header",
      table: "Table1",
      header: "Fund",
      names: ["Fund", "Line"],
    }),
    last_visible_sheet: () => ({ code: "last_visible_sheet", sheet: "Lines" }),
    fill_would_overwrite: () => ({ code: "fill_would_overwrite", cells: [cell(rnd), cell(rnd)] }),
    ambiguous_label: () => ({
      code: "ambiguous_label",
      axis: "row",
      label: "Elm Ford",
      matches: [{ at: "Lines!B120", row: "120" }],
    }),
    label_not_found: () => ({
      code: "label_not_found",
      axis: "column",
      label: "FY28",
      closest: [{ at: "Lines!D4", text: "FY27 request" }],
    }),
  };
}
