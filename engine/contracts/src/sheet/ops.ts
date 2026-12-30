// A workbook batch and its key; the types of SheetOp are in @agentic-office/types (types/src/sheet.ts). One call is
// one batch, applied all or none.
import type {
  CallId,
  CellAt,
  ChartOp,
  ChartSeriesIn,
  DraftRev,
  FormatCells,
  IdempotencyKey,
  OpId,
  ProposalId,
  RangeAt,
  SheetOp,
} from "@agentic-office/types";
import { keyOfNormalized } from "../idempotency.ts";
/** 1 to 100 ops, at most 5,000 cells. Every address and expect names draft `base`. */
export interface SheetBatch {
  readonly base: DraftRev;
  readonly ops: readonly SheetOp[];
  readonly note?: string;
}
/** A workbook op as the proposal records it: with its own base, so replay and doc.revert map it again. */
export interface SheetSource {
  readonly sheet: SheetOp;
  readonly base: DraftRev;
}
export interface SheetProposalEntry {
  readonly op: OpId;
  readonly call: CallId;
  readonly source: SheetSource;
  readonly state: "live" | "reverted" | "displaced";
}

const cell = (c: CellAt): unknown[] => [c.sheet, c.row, c.col];
const range = (r: RangeAt): unknown[] => [r.sheet, r.top, r.left, r.bottom, r.right];
const valueOf = (v: unknown): unknown => (v === undefined ? null : v);

function normalize(op: SheetOp): unknown[] {
  switch (op.op) {
    case "set_cells":
      return [
        op.op,
        op.items.map((i) => [
          range(i.at),
          valueOf(i.expect),
          valueOf(i.value),
          valueOf(i.values),
          i.departure ?? false,
        ]),
      ];
    case "fill":
      return [
        op.op,
        op.fills.map((f) => [
          range(f.range),
          f.formula ?? null,
          f.like === undefined ? null : cell(f.like),
          valueOf(f.expect),
          (f.overwrites ?? []).map(cell),
        ]),
      ];
    case "insert":
      return [
        op.op,
        op.sheet,
        op.axis,
        op.before,
        op.count,
        op.values ?? null,
        op.header ?? null,
        op.formula ?? null,
        op.numberFormat ?? null,
      ];
    case "join_rows":
      return [op.op, op.sheet, range(op.list), op.headed, op.count, (op.keep ?? []).map(cell)];
    case "delete":
      return [op.op, op.sheet, op.axis, op.spans.map((s) => [s.first, s.last, [...s.expect]])];
    case "format":
      return formatKey(op);
    case "add_sheet":
      return [op.op, op.name, op.after, op.like?.sheet ?? null, op.like?.empty ?? false];
    case "rename_sheet":
      return [op.op, op.sheet, op.to];
    case "move_sheet":
      return [op.op, op.sheet, op.after];
    case "delete_sheet":
      return [op.op, op.sheet, op.expectUsed];
    case "hide_sheet":
    case "unhide_sheet":
    case "open_sheet":
      return [op.op, op.sheet];
    case "add_chart":
    case "edit_chart":
    case "delete_chart":
      return chartKey(op);
    case "sort_rows":
      return [op.op, op.sheet, op.rows, op.cols, op.by.map((k) => [k.col, k.descending])];
    case "set_notes":
      return [op.op, op.sheet, op.items.map((i) => [cell(i.at), i.text, valueOf(i.expect), ...(i.link === true ? ["link"] : [])])];
  }
}

const chartRange = (r: RangeAt | null): unknown => (r === null ? null : range(r));
const series = (s: ChartSeriesIn): unknown[] => [
  range(s.values),
  s.name === undefined ? null : "text" in s.name ? ["text", s.name.text] : cell(s.name),
];

/** A target or an op with no width, no freeze and no print keys as it did before any existed. */
function formatKey(op: FormatCells): unknown[] {
  const targets = op.targets.map((t) => [
    range(t.range),
    "like" in t
      ? t.only !== undefined
        ? ["like", cell(t.like), "only", ...t.only]
        : t.keepNumber === true
          ? ["like", cell(t.like), "keep number"]
          : ["like", cell(t.like)]
      : "style" in t
        ? ["style", t.style]
        : "props" in t
          ? ["props", t.props]
          : "width" in t
            ? ["width"]
            : ["table"],
    ...(t.width === undefined ? [] : [t.width]),
    ...(t.table === undefined ? [] : [["table", t.table.name, t.table.style]]),
  ]);
  const f = op.freeze;
  const panes = f === undefined ? [op.op, targets] : [op.op, targets, [f.sheet, f.rows, f.cols]];
  const lines = op.lines?.map((l) => [range(l.range), "height" in l ? l.height : l.hidden]);
  const base = lines === undefined ? panes : [...panes, ["lines", lines]];
  const rules =
    op.rules === undefined
      ? []
      : [
          [
            "rules",
            op.rules.map((r) => [
              r.kind,
              r.sheet,
              r.from.map(range),
              r.to.map(range),
              ...(r.list === undefined ? [] : [r.list]),
              ...(r.takes === undefined ? [] : [r.takes]),
              ...(r.says === undefined ? [] : [r.says]),
            ]),
          ],
        ];
  const p = op.print;
  if (p === undefined) return [...base, ...rules];
  const rows =
    p.titleRows === undefined ? "keep" : p.titleRows && [p.titleRows.first, p.titleRows.last];
  // A set-up that names no columns keys as it did before columns could repeat.
  const cols =
    p.titleCols === undefined ? [] : [p.titleCols && [p.titleCols.first, p.titleCols.last]];
  return [
    ...base,
    ["print", p.sheet, rows, p.fitWidth ?? "keep", p.landscape ?? "keep", ...cols],
    ...(p.page === undefined ? [] : [["page", p.page]]),
    ...rules,
  ];
}

const kept = (v: string | null | undefined): string | null => (v === undefined ? "keep" : v);
/**
 * An op with no axes, no number format, no legend, no label place, no stacking, no first end, no value labels and no
 * alt text keys as it did before any existed.
 */
function finishKey(op: Extract<ChartOp, { op: "add_chart" | "edit_chart" }>): unknown[] {
  const stack = op.stack === undefined ? [] : [op.stack];
  const first = [
    ...(op.firstAt === undefined ? [] : [["first", op.firstAt]]),
    ...(op.labels === undefined ? [] : [["labels", op.labels]]),
    ...(op.alt === undefined ? [] : [["alt", op.alt]]),
  ];
  const look =
    op.legend === undefined && op.tickLabels === undefined && op.stack === undefined
      ? first
      : [["look", kept(op.legend), op.tickLabels ?? "keep", ...stack], ...first];
  return op.axes === undefined && op.numberFormat === undefined
    ? look
    : [[kept(op.axes?.categories), kept(op.axes?.values)], kept(op.numberFormat), ...look];
}

function chartKey(op: ChartOp): unknown[] {
  switch (op.op) {
    case "add_chart":
      return [
        op.op,
        op.sheet,
        op.kind,
        op.title,
        chartRange(op.categories),
        op.series.map(series),
        chartRange(op.at),
        ...finishKey(op),
      ];
    case "edit_chart":
      return [
        op.op,
        op.sheet,
        op.chart,
        op.expect,
        valueOf(op.title),
        op.categories === undefined ? "keep" : chartRange(op.categories),
        op.series === undefined ? "keep" : op.series.map(series),
        ...finishKey(op),
        ...(op.at === undefined ? [] : [["at", range(op.at)]]),
      ];
    case "delete_chart":
      return [op.op, op.sheet, op.chart, op.expect];
  }
}

/**
 * Over `base` and the normalized ops, with note left out. Unlike a Word anchor, an address names a cell only in the
 * draft it was read in, so the same ops at another base are another write.
 */
export function deriveSheetIdempotencyKey(proposal: ProposalId, batch: SheetBatch): IdempotencyKey {
  return keyOfNormalized(proposal, [batch.base, batch.ops.map(normalize)]);
}

