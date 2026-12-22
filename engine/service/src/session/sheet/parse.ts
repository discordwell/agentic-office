// A workbook write tool's wire input as ops of the core: every address parsed in draft `base`, sheets resolved
// through the renames since, and its repairs noted. The base rule (resolve-call.ts) maps the ops to the current draft
// after this; nothing here reads a cell's content but a label or a header.
import type {
  CellItem,
  FormatTargetInput,
  RefusalReason,
  SheetFillInput,
  SheetFormatInput,
  SheetReceiptNote,
  SheetSetInput,
} from "@agentic-office/contracts";
import {
  columnLetters,
  type CellAt,
  type DraftRev,
  type FillFormula,
  type FormatCells,
  type FormatProps,
  type FreezePanes,
  type SetCells,
  type SheetOp,
  type StyleClassId,
} from "@agentic-office/types";
import { labelTarget } from "./labels.ts";
import { addressOf, callSheet, sheetFor, type CallSheet } from "./names.ts";
import { notesOp } from "./parse-notes.ts";
import { printOf } from "./parse-print.ts";
import type { SentOp, SheetView } from "./types.ts";

export type OpsParsed =
  | {
      readonly ok: true;
      readonly ops: readonly SheetOp[];
      readonly sent: readonly SentOp[];
      readonly notes: readonly SheetReceiptNote[];
    }
  | { readonly ok: false; readonly reason: RefusalReason };

const bad = (path: string, problem: string, expected: string): RefusalReason => ({
  code: "invalid_input",
  issues: [{ path, problem, expected, didYouMean: null }],
});
const isReason = (x: unknown): x is RefusalReason =>
  typeof x === "object" && x !== null && "code" in x;

function cellOf(
  view: SheetView,
  text: string,
  call: CallSheet,
  field: string,
  notes: SheetReceiptNote[],
): CellAt | RefusalReason {
  const a = addressOf(view, text, call, field, notes);
  if (isReason(a)) return a;
  if (a.range.top !== a.range.bottom || a.range.left !== a.range.right)
    return bad(field, `"${text}" names more than one cell`, "one cell, such as D6");
  return { sheet: a.range.sheet, row: a.range.top, col: a.range.left };
}

const sentOf = (texts: readonly string[], guard: SentOp["guard"], base: DraftRev): SentOp => ({
  sent: `${texts.slice(0, 3).join(", ")}${texts.length > 3 ? ` and ${texts.length - 3} more` : ""} in draft ${base}`,
  guard,
});

export function setOp(view: SheetView, input: SheetSetInput, labels: boolean): OpsParsed {
  const base = input.base as DraftRev;
  const call = callSheet(view, input.sheet, base);
  if (isReason(call)) return { ok: false, reason: call };
  const notes: SheetReceiptNote[] = [];
  const items: SetCells["items"][number][] = [];
  const texts: string[] = [];
  let byLabel = false;
  for (const [i, c] of input.cells.entries()) {
    const field = `cells[${i}].at`;
    const at = labels && c.at === undefined ? labelTarget(view, c, call, i) : null;
    if (at !== null && isReason(at)) return { ok: false, reason: at };
    if (at !== null) byLabel = true;
    if (at === null && c.at === undefined)
      return { ok: false, reason: bad(field, "no cell named", "`at`, such as D6") };
    const addr =
      at !== null
        ? {
            range: { sheet: at.sheet, top: at.row, left: at.col, bottom: at.row, right: at.col },
            text: `${columnLetters(at.col)}${at.row}`,
          }
        : addressOf(view, c.at ?? "", call, field, notes);
    if (isReason(addr)) return { ok: false, reason: addr };
    texts.push(addr.text);
    items.push(itemOf(c, addr.range));
  }
  const guard = byLabel
    ? "labels"
    : items.some((i) => i.expect !== undefined)
      ? "expect"
      : "base_only";
  return { ok: true, ops: [{ op: "set_cells", items }], sent: [sentOf(texts, guard, base)], notes };
}

function itemOf(c: CellItem, at: SetCells["items"][number]["at"]): SetCells["items"][number] {
  return {
    at,
    ...(c.expect === undefined ? {} : { expect: c.expect }),
    ...(c.value === undefined ? {} : { value: c.value }),
    ...(c.values === undefined ? {} : { values: c.values }),
    ...(c.departure === undefined ? {} : { departure: c.departure }),
  };
}

export function fillOp(view: SheetView, input: SheetFillInput): OpsParsed {
  const base = input.base as DraftRev;
  const call = callSheet(view, input.sheet, base);
  if (isReason(call)) return { ok: false, reason: call };
  const notes: SheetReceiptNote[] = [];
  const fills: FillFormula["fills"][number][] = [];
  const texts: string[] = [];
  for (const [i, f] of input.fills.entries()) {
    const range = addressOf(view, f.range, call, `fills[${i}].range`, notes);
    if (isReason(range)) return { ok: false, reason: range };
    if ((f.formula === undefined) === (f.like === undefined))
      return {
        ok: false,
        reason: bad(
          `fills[${i}]`,
          "a fill takes exactly one of formula and like",
          "formula or like",
        ),
      };
    const like =
      f.like === undefined ? undefined : cellOf(view, f.like, call, `fills[${i}].like`, notes);
    if (like !== undefined && isReason(like)) return { ok: false, reason: like };
    const overwrites: CellAt[] = [];
    for (const [k, o] of (f.overwrites ?? []).entries()) {
      const at = cellOf(view, o, call, `fills[${i}].overwrites[${k}]`, notes);
      if (isReason(at)) return { ok: false, reason: at };
      overwrites.push(at);
    }
    texts.push(range.text);
    fills.push({
      range: range.range,
      ...(f.formula === undefined ? {} : { formula: f.formula }),
      ...(like === undefined ? {} : { like }),
      ...(f.expect === undefined ? {} : { expect: f.expect }),
      ...(f.overwrites === undefined ? {} : { overwrites }),
    });
  }
  const guard = fills.some((f) => f.expect !== undefined) ? "expect" : "base_only";
  return { ok: true, ops: [{ op: "fill", fills }], sent: [sentOf(texts, guard, base)], notes };
}

const PROPS = [
  "numberFormat",
  "bold",
  "italic",
  "fill",
  "color",
  "align",
  "wrap",
  "size",
  "indent",
  "border",
  "underline",
  "strike",
  "font",
  "vertical",
  "rotate",
] as const;

function propsOf(t: FormatTargetInput): FormatProps | null {
  const out: Record<string, unknown> = {};
  for (const k of PROPS) if (t[k] !== undefined) out[k] = t[k];
  return Object.keys(out).length === 0 ? null : out;
}

type Target = FormatCells["targets"][number];

/** One wire target: a cell format by exactly one of like, style and properties, a width, or both. */
function targetOf(
  view: SheetView,
  t: FormatTargetInput,
  i: number,
  range: Target["range"],
  call: CallSheet,
  notes: SheetReceiptNote[],
): Target | RefusalReason {
  const props = propsOf(t);
  const kinds = [t.like !== undefined, t.style !== undefined, props !== null].filter(Boolean);
  if (kinds.length > 1 || (kinds.length === 0 && t.width === undefined && t.table === undefined))
    return bad(
      `targets[${i}]`,
      "a target takes one of like, style and properties, and may add width and table",
      "like, style, properties such as numberFormat, width, or table",
    );
  const table =
    t.table === undefined
      ? undefined
      : t.table === true
        ? { name: null, style: null }
        : { name: t.table.name ?? null, style: t.table.style ?? null };
  const width = {
    ...(t.width === undefined ? {} : { width: t.width }),
    ...(table === undefined ? {} : { table }),
  };
  if (t.keepNumber === true && t.like === undefined)
    return bad(`targets[${i}].keepNumber`, "keepNumber goes with like", "like with keepNumber");
  if (t.only !== undefined && t.like === undefined)
    return bad(`targets[${i}].only`, "only goes with like", "like with only");
  if (t.like !== undefined) {
    const like = cellOf(view, t.like, call, `targets[${i}].like`, notes);
    const keep = t.keepNumber === true ? { keepNumber: true as const } : {};
    const only = t.only === undefined ? {} : { only: t.only };
    return isReason(like) ? like : { range, like, ...keep, ...only, ...width };
  }
  if (t.style !== undefined) return { range, style: t.style as StyleClassId, ...width };
  if (props !== null) return { range, props, ...width };
  if (t.width !== undefined) return { range, ...width, width: t.width };
  return { range, table: table ?? { name: null, style: null } };
}

/** The format op of a call: its targets, its freeze and its print set-up; null when it sends none of them. */
function lookOp(
  view: SheetView,
  input: SheetFormatInput,
  call: CallSheet,
  notes: SheetReceiptNote[],
): { readonly op: FormatCells; readonly texts: string[] } | RefusalReason | null {
  const targets: Target[] = [];
  const texts: string[] = [];
  for (const [i, t] of (input.targets ?? []).entries()) {
    const range = addressOf(view, t.range, call, `targets[${i}].range`, notes);
    if (isReason(range)) return range;
    const target = targetOf(view, t, i, range.range, call, notes);
    if (isReason(target)) return target;
    texts.push(range.text);
    targets.push(target);
  }
  let freeze: FreezePanes | undefined;
  if (input.freeze !== undefined) {
    const sheet = sheetFor(view, null, call, notes);
    if (isReason(sheet)) return sheet;
    freeze = { sheet, rows: input.freeze.rows ?? 0, cols: input.freeze.columns ?? 0 };
    texts.push(`freeze ${freeze.rows} rows, ${freeze.cols} columns`);
  }
  const print = input.print === undefined ? undefined : printOf(view, input.print, call, notes);
  if (print !== undefined && isReason(print)) return print;
  if (print !== undefined) texts.push("print set-up");
  if (input.targets === undefined && freeze === undefined && print === undefined) return null;
  const op: FormatCells = {
    op: "format",
    targets,
    ...(freeze === undefined ? {} : { freeze }),
    ...(print === undefined ? {} : { print }),
  };
  return { op, texts };
}

export function formatOp(view: SheetView, input: SheetFormatInput): OpsParsed {
  const base = input.base as DraftRev;
  const call = callSheet(view, input.sheet, base);
  if (isReason(call)) return { ok: false, reason: call };
  if ([input.targets, input.freeze, input.print, input.notes].every((x) => x === undefined))
    return {
      ok: false,
      reason: bad(
        "targets",
        "the call has no targets, freeze, print or notes",
        "`targets`, `freeze`, `print`, `notes`, or any of them",
      ),
    };
  const notes: SheetReceiptNote[] = [];
  const look = lookOp(view, input, call, notes);
  if (look !== null && isReason(look)) return { ok: false, reason: look };
  const noted = input.notes === undefined ? undefined : notesOp(view, input.notes, call, notes);
  if (noted !== undefined && isReason(noted)) return { ok: false, reason: noted };
  const ops: SheetOp[] = [];
  const sent: SentOp[] = [];
  if (look !== null) {
    ops.push(look.op);
    sent.push(sentOf(look.texts, "base_only", base));
  }
  if (noted !== undefined) {
    ops.push(noted);
    const guard = noted.items.some((n) => n.expect !== undefined) ? "expect" : "base_only";
    sent.push(
      sentOf(
        (input.notes ?? []).map((n) => `note ${n.at}`),
        guard,
        base,
      ),
    );
  }
  return { ok: true, ops, sent, notes };
}
