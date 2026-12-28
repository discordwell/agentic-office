// A workbook batch and the schemas of SheetOp, whose types are in
// @agentic-office/types (types/src/sheet.ts). One call is one batch, applied all or none.
import { z } from "zod";
import { CallIdSchema, type Schema } from "@agentic-office/tools";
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
import { LOOK_PARTS } from "@agentic-office/types";
import { keyOfNormalized } from "../idempotency.ts";
import { DraftRevSchema, opt, OpIdSchema } from "../schemas.ts";
import { BorderLinesSchema } from "../tools/sheet-format-inputs.ts";
import { ExpectSchema, ValueInputSchema } from "../tools/sheet-inputs.ts";
import { CellAtSchema, RangeAtSchema, SheetKeySchema, StyleClassIdSchema } from "./model-values.ts";
import { PageChangesSchema } from "./page-settings.ts";
import { ChartKindSchema } from "./receipt-layout.ts";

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

const MAX_OPS = 100;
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

const line = z.number().int().min(1);
const valueRows = z.array(z.array(ValueInputSchema));
const propsSchema = z.strictObject({
  numberFormat: opt(z.string().min(1)),
  bold: opt(z.boolean()),
  italic: opt(z.boolean()),
  fill: opt(z.nullable(z.string())),
  color: opt(z.nullable(z.string())),
  align: opt(z.enum(["left", "center", "right"])),
  wrap: opt(z.boolean()),
  size: opt(z.number().min(1).max(409)),
  indent: opt(z.number().int().min(0).max(250)),
  border: opt(z.union([z.boolean(), BorderLinesSchema])),
  underline: opt(z.boolean()),
  strike: opt(z.boolean()),
  font: opt(z.string().min(1).max(31)),
  vertical: opt(z.enum(["top", "center", "bottom"])),
  rotate: opt(z.number().int().min(-90).max(90)),
});
const widthSchema = z.union([z.number().min(1).max(255), z.literal("fit")]);
const seriesSchema = z.strictObject({
  values: RangeAtSchema,
  name: opt(z.union([CellAtSchema, z.strictObject({ text: z.string() })])),
});
const axesSchema = z.strictObject({
  categories: opt(z.nullable(z.string())),
  values: opt(z.nullable(z.string())),
});
const finish = {
  axes: opt(axesSchema),
  numberFormat: opt(z.nullable(z.string())),
  legend: opt(z.nullable(z.enum(["r", "t", "l", "b", "tr"]))),
  tickLabels: opt(z.enum(["nextTo", "low", "high", "none"])),
  stack: opt(z.nullable(z.enum(["stacked", "percent"]))),
  firstAt: opt(z.enum(["top", "bottom"])),
  labels: opt(z.boolean()),
  alt: opt(z.nullable(z.string())),
};
const tableSchema = z.strictObject({ name: z.nullable(z.string()), style: z.nullable(z.string()) });
const extras = { width: opt(widthSchema), table: opt(tableSchema) };
export const SheetOpSchema: Schema<SheetOp> = z.discriminatedUnion("op", [
  z.strictObject({
    op: z.literal("set_cells"),
    items: z.array(
      z.strictObject({
        at: RangeAtSchema,
        expect: opt(ExpectSchema),
        value: opt(ValueInputSchema),
        values: opt(valueRows),
        departure: opt(z.boolean()),
        split: opt(z.literal(true)),
      }),
    ),
  }),
  z.strictObject({
    op: z.literal("fill"),
    fills: z.array(
      z.strictObject({
        range: RangeAtSchema,
        formula: opt(z.string()),
        like: opt(CellAtSchema),
        expect: opt(ExpectSchema),
        overwrites: opt(z.array(CellAtSchema)),
        split: opt(z.literal(true)),
      }),
    ),
  }),
  z.strictObject({
    op: z.literal("insert"),
    sheet: SheetKeySchema,
    axis: z.enum(["rows", "cols"]),
    before: line,
    count: z.number().int().min(1).max(1_000),
    values: opt(z.array(z.record(z.string().regex(/^\d+$/u), ValueInputSchema))),
    header: opt(z.string()),
    formula: opt(z.string()),
    numberFormat: opt(z.string()),
  }),
  z.strictObject({
    op: z.literal("join_rows"),
    sheet: SheetKeySchema,
    list: RangeAtSchema,
    headed: z.boolean(),
    count: z.number().int().min(1).max(1_048_575),
    keep: opt(z.array(CellAtSchema)),
  }),
  z.strictObject({
    op: z.literal("delete"),
    sheet: SheetKeySchema,
    axis: z.enum(["rows", "cols"]),
    spans: z.array(z.strictObject({ first: line, last: line, expect: z.array(z.string()) })),
    breaks: opt(z.literal(true)),
  }),
  z.strictObject({
    op: z.literal("format"),
    targets: z.array(
      z.union([
        z.strictObject({
          range: RangeAtSchema,
          like: CellAtSchema,
          keepNumber: opt(z.literal(true)),
          only: opt(z.array(z.enum(LOOK_PARTS)).min(1)),
          ...extras,
        }),
        z.strictObject({ range: RangeAtSchema, style: StyleClassIdSchema, ...extras }),
        z.strictObject({ range: RangeAtSchema, props: propsSchema, ...extras }),
        z.strictObject({ range: RangeAtSchema, width: widthSchema, table: opt(tableSchema) }),
        z.strictObject({ range: RangeAtSchema, table: tableSchema }),
      ]),
    ),
    lines: opt(
      z.array(
        z.union([
          z.strictObject({ range: RangeAtSchema, height: z.union([z.number().min(1).max(409), z.literal("fit")]) }),
          z.strictObject({ range: RangeAtSchema, hidden: z.boolean() }),
        ]),
      ),
    ),
    freeze: opt(
      z.strictObject({
        sheet: SheetKeySchema,
        rows: z.number().int().min(0),
        cols: z.number().int().min(0),
      }),
    ),
    print: opt(
      z.strictObject({
        sheet: SheetKeySchema,
        titleRows: opt(z.nullable(z.strictObject({ first: line, last: line }))),
        titleCols: opt(z.nullable(z.strictObject({ first: line, last: line }))),
        fitWidth: opt(z.boolean()),
        landscape: opt(z.boolean()),
        page: opt(PageChangesSchema),
      }),
    ),
    rules: opt(
      z.array(
        z.strictObject({
          kind: z.enum(["conditional", "validation", "filter", "merge"]),
          sheet: SheetKeySchema,
          from: z.array(RangeAtSchema),
          to: z.array(RangeAtSchema),
          list: opt(z.string().min(1)),
          takes: opt(
            z.strictObject({
              type: z.enum(["whole", "decimal", "date", "time", "textLength", "custom", "list"]),
              operator: z.nullable(z.string()),
              formula1: z.string(),
              formula2: z.nullable(z.string()),
            }),
          ),
          says: opt(z.strictObject({ hint: opt(z.nullable(z.string())), error: opt(z.nullable(z.string())) })),
        }),
      ),
    ),
  }),
  z.strictObject({
    op: z.literal("add_sheet"),
    name: z.string(),
    after: z.nullable(SheetKeySchema),
    like: z.exactOptional(z.strictObject({ sheet: SheetKeySchema, empty: z.boolean() })),
  }),
  z.strictObject({ op: z.literal("rename_sheet"), sheet: SheetKeySchema, to: z.string() }),
  z.strictObject({
    op: z.literal("move_sheet"),
    sheet: SheetKeySchema,
    after: z.nullable(SheetKeySchema),
  }),
  z.strictObject({ op: z.literal("delete_sheet"), sheet: SheetKeySchema, expectUsed: z.string(), breaks: opt(z.literal(true)) }),
  z.strictObject({ op: z.literal("hide_sheet"), sheet: SheetKeySchema }),
  z.strictObject({ op: z.literal("unhide_sheet"), sheet: SheetKeySchema }),
  z.strictObject({ op: z.literal("open_sheet"), sheet: SheetKeySchema }),
  z.strictObject({
    op: z.literal("add_chart"),
    sheet: SheetKeySchema,
    kind: ChartKindSchema,
    title: z.nullable(z.string()),
    categories: z.nullable(RangeAtSchema),
    series: z.array(seriesSchema),
    at: z.nullable(RangeAtSchema),
    ...finish,
  }),
  z.strictObject({
    op: z.literal("edit_chart"),
    sheet: SheetKeySchema,
    chart: z.number().int().min(1),
    expect: z.string(),
    title: opt(z.nullable(z.string())),
    categories: opt(z.nullable(RangeAtSchema)),
    series: opt(z.array(seriesSchema)),
    ...finish,
  }),
  z.strictObject({
    op: z.literal("delete_chart"),
    sheet: SheetKeySchema,
    chart: z.number().int().min(1),
    expect: z.string(),
  }),
  z.strictObject({
    op: z.literal("sort_rows"),
    sheet: SheetKeySchema,
    rows: z.tuple([line, line]),
    cols: z.tuple([line, line]),
    by: z.array(z.strictObject({ col: line, descending: z.boolean() })).min(1),
  }),
  z.strictObject({
    op: z.literal("set_notes"),
    sheet: SheetKeySchema,
    items: z.array(
      z.strictObject({
        at: CellAtSchema,
        text: z.nullable(z.string()),
        expect: opt(z.string()),
        author: opt(z.string().min(1)),
        link: opt(z.literal(true)),
        by: opt(z.strictObject({ author: z.string(), date: z.string() })),
        answer: opt(z.literal(true)),
      }),
    ),
  }),
]);
export const SheetBatchSchema: Schema<SheetBatch> = z.strictObject({
  base: DraftRevSchema,
  ops: z.array(SheetOpSchema).min(1).max(MAX_OPS),
  note: opt(z.string()),
});
export const SheetSourceSchema: Schema<SheetSource> = z.strictObject({
  sheet: SheetOpSchema,
  base: DraftRevSchema,
});
export const SheetProposalEntrySchema: Schema<SheetProposalEntry> = z.strictObject({
  op: OpIdSchema,
  call: CallIdSchema,
  source: SheetSourceSchema,
  state: z.enum(["live", "reverted", "displaced"]),
});
