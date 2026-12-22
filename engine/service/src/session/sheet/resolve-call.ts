// A workbook call's base rule: every target of every op through resolve.ts and every formula it carries through
// forward.ts, the batch rewritten to the current draft, and the wire input rewritten with it by wire-at.ts, so a
// corrected call names current addresses, current formulas and the current base. address_shifted prints both
// readings as whole calls.
import type {
  RefusalFacts,
  RefusalReason,
  SheetReceiptNote,
  ShownCell,
} from "@agentic-office/contracts";
import {
  formatA1,
  type CellAt,
  type Expect,
  type RangeAt,
  type SheetOp,
} from "@agentic-office/types";
import { shownAt } from "../../core/sheet-ops/context.ts";
import { chartMoved, notesMoved, sortMoved } from "./chart-move.ts";
import { forwardOp } from "./forward.ts";
import { a1 } from "./names.ts";
import {
  mappingOf,
  resolveLine,
  resolveRange,
  resolveSheet,
  sentText,
  type Mapping,
} from "./resolve.ts";
import type { SheetCall, SheetView } from "./types.ts";
import { wireAt } from "./wire-at.ts";

type Input = Readonly<Record<string, unknown>>;
type CorrectedCall = NonNullable<RefusalFacts["corrected"]>;
const LISTS: Readonly<Record<string, readonly [string, string]>> = {
  "sheet.set": ["cells", "at"],
  "sheet.fill": ["fills", "range"],
  "sheet.format": ["targets", "range"],
};

/** The wire item at `i` of the call's list. */
function itemAt(input: Input, tool: string, i: number): Input {
  const list = LISTS[tool];
  const items = list === undefined ? undefined : input[list[0]];
  return Array.isArray(items) ? ((items[i] ?? {}) as Input) : {};
}

/** The call with item `i` of its list replaced. */
function withItem(input: Input, tool: string, i: number, item: Input): Input {
  const list = LISTS[tool];
  const items = list === undefined ? undefined : input[list[0]];
  if (list === undefined || !Array.isArray(items)) return input;
  return { ...input, [list[0]]: (items as unknown[]).map((it, k) => (k === i ? item : it)) };
}

const area = (r: RangeAt) => ({ top: r.top, left: r.left, bottom: r.bottom, right: r.right });

/** What a reading's cell holds, as expect takes it: the number, the formula, or the text shown. */
function heldExpect(c: ShownCell): Expect {
  if (c.formula !== null) return c.formula;
  const n = Number(c.raw);
  return c.raw !== "" && Number.isFinite(n) && /^-?[\d.]+(e[-+]?\d+)?$/iu.test(c.raw) ? n : c.shown;
}

interface Sent {
  readonly call: SheetCall;
  /** The wire input as the model sent it. */
  readonly input: Input;
  /** The wire input at the current draft, or null when it has no corrected form. */
  readonly wire: Input | null;
}

/** The two readings of an address_shifted call, each a whole call at the current base: the mapped item as the current
 * draft names it, and the literal one as the model wrote it, its address and formulas taken as the current draft's. */
function shifted(
  m: Mapping,
  sent: Sent,
  i: number,
  s: { readonly sent: RangeAt; readonly mapped: RangeAt },
): RefusalReason {
  const { tool } = sent.call;
  const model = m.view.state.model;
  const sheet = model.sheets.find((x) => x.key === s.mapped.sheet);
  const field = LISTS[tool]?.[1] ?? "at";
  const base = { ...(sent.wire ?? sent.input), base: m.view.draft };
  const reading = (r: RangeAt, literal: boolean) => {
    const at: CellAt = { sheet: r.sheet, row: r.top, col: r.left };
    const holds = sheet === undefined ? null : shownAt(model, sheet, at);
    const expect = holds === null ? null : heldExpect(holds);
    const own = itemAt(literal ? sent.input : base, tool, i);
    const named = own[field];
    const text =
      typeof named === "string" && named.includes("!")
        ? a1(m.view, r.sheet, area(r))
        : formatA1(area(r), null);
    const call: CorrectedCall = {
      tool,
      input: withItem(base, tool, i, { ...own, [field]: text, expect }),
    };
    return { at: a1(m.view, r.sheet, area(r)), holds: holds as ShownCell, call };
  };
  return {
    code: "address_shifted",
    at: sentText(m, s.sent.sheet, area(s.sent)),
    base: m.base,
    current: m.view.draft,
    readings: [reading(s.mapped, false), reading(s.sent, true)],
  };
}

type Item = { readonly range: RangeAt; readonly expect?: Expect };

/** Each item's range mapped. */
function mapItems<T extends Item>(
  m: Mapping,
  sent: Sent,
  items: readonly T[],
  content = true,
): T[] | RefusalReason {
  const out: T[] = [];
  for (const [i, it] of items.entries()) {
    const r = resolveRange(m, it.range, it.expect, content);
    if (!r.ok) return "shifted" in r ? shifted(m, sent, i, r.shifted) : r.reason;
    out.push({ ...it, range: r.range });
  }
  return out;
}

const atOf = (c: CellAt): RangeAt => ({
  sheet: c.sheet,
  top: c.row,
  left: c.col,
  bottom: c.row,
  right: c.col,
});
const cellOfRange = (r: RangeAt): CellAt => ({ sheet: r.sheet, row: r.top, col: r.left });

function mapCell(m: Mapping, c: CellAt): CellAt | RefusalReason {
  const r = resolveRange(m, atOf(c), undefined);
  if (r.ok) return cellOfRange(r.range);
  return "reason" in r ? r.reason : { code: "invalid_input", issues: [] };
}

type OpOf<K extends SheetOp["op"]> = Extract<SheetOp, { op: K }>;
type Mapped<K extends SheetOp["op"]> = OpOf<K> | RefusalReason;

function resolveFill(m: Mapping, sent: Sent, op: OpOf<"fill">): Mapped<"fill"> {
  const fills = mapItems(m, sent, op.fills);
  if (!Array.isArray(fills)) return fills;
  const out: typeof fills = [];
  for (const f of fills) {
    const like = f.like === undefined ? undefined : mapCell(m, f.like);
    if (like !== undefined && "code" in like) return like;
    const overwrites = (f.overwrites ?? []).map((o) => mapCell(m, o));
    const bad = overwrites.find((o): o is RefusalReason => "code" in o);
    if (bad !== undefined) return bad;
    out.push({
      ...f,
      ...(like === undefined ? {} : { like }),
      ...(f.overwrites === undefined ? {} : { overwrites: overwrites as CellAt[] }),
    });
  }
  return { op: "fill", fills: out };
}

function resolveFormat(m: Mapping, sent: Sent, op: OpOf<"format">): Mapped<"format"> {
  const targets = mapItems(m, sent, op.targets, false);
  if (!Array.isArray(targets)) return targets;
  const out: (typeof op.targets)[number][] = [];
  for (const t of targets) {
    if (!("like" in t)) {
      out.push(t);
      continue;
    }
    const like = mapCell(m, t.like);
    if ("code" in like) return like;
    out.push({ ...t, like });
  }
  return { ...op, targets: out };
}

function resolveDelete(m: Mapping, op: OpOf<"delete">): Mapped<"delete"> {
  const spans: (typeof op.spans)[number][] = [];
  for (const s of op.spans) {
    const first = resolveLine(m, op.sheet, op.axis, s.first);
    const last = resolveLine(m, op.sheet, op.axis, s.last);
    if (!first.ok) return first.reason;
    if (!last.ok) return last.reason;
    spans.push({ ...s, first: first.line, last: last.line });
  }
  return { ...op, spans };
}

function resolveOp(m: Mapping, sent: Sent, op: SheetOp): SheetOp | RefusalReason {
  switch (op.op) {
    case "set_cells": {
      const items = mapItems(
        m,
        sent,
        op.items.map((i) => ({ ...i, range: i.at })),
      );
      if (!Array.isArray(items)) return items;
      return {
        op: "set_cells",
        items: items.map(({ range, ...rest }) => ({ ...rest, at: range })),
      };
    }
    case "fill":
      return resolveFill(m, sent, op);
    case "format":
      return resolveFormat(m, sent, op);
    case "insert": {
      const r = resolveLine(m, op.sheet, op.axis, op.before);
      return r.ok ? { ...op, before: r.line } : r.reason;
    }
    case "delete":
      return resolveDelete(m, op);
    case "join_rows": {
      const list = mapRange(m, op.list);
      return "code" in list ? list : { ...op, list };
    }
    case "add_sheet":
      return op;
    case "rename_sheet":
    case "move_sheet":
    case "delete_sheet":
    case "hide_sheet":
    case "unhide_sheet":
    case "open_sheet":
      return resolveSheet(m, op.sheet) ?? op;
    case "add_chart":
    case "edit_chart":
    case "delete_chart":
      return chartMoved(
        op,
        (r) => mapRange(m, r),
        (x): x is RefusalReason => "code" in x,
      );
    case "sort_rows":
      return sortMoved(
        op,
        (r) => mapRange(m, r),
        (x): x is RefusalReason => "code" in x,
      );
    case "set_notes":
      return notesMoved(
        op,
        (r) => mapRange(m, r),
        (x): x is RefusalReason => "code" in x,
      );
  }
}

function mapRange(m: Mapping, r: RangeAt): RangeAt | RefusalReason {
  const x = resolveRange(m, r, undefined, false);
  if (x.ok) return x.range;
  return "reason" in x ? x.reason : { code: "invalid_input", issues: [] };
}

export interface Resolved {
  readonly call: SheetCall;
  /** The wire input at the current draft's addresses and base: what a later corrected call is made from. */
  readonly input: Input;
}

/** A refusal of the base rule, with the call at the current draft that its corrected call is made from. */
export interface Unresolved {
  readonly ok: false;
  readonly reason: RefusalReason;
  readonly input: Input | null;
}

/** The base rule; `base` past the current draft is invalid input, and a call at the current draft passes as it is. */
export function resolveCall(
  view: SheetView,
  call: SheetCall,
  input: Input,
): ({ readonly ok: true; readonly notes: readonly SheetReceiptNote[] } & Resolved) | Unresolved {
  const base = call.batch.base;
  if (base > view.draft)
    return {
      ok: false,
      input: null,
      reason: {
        code: "invalid_input",
        issues: [
          {
            path: "base",
            problem: `draft ${base} does not exist yet`,
            expected: `the draft number from your latest result, at most ${view.draft}`,
            didYouMean: String(view.draft),
          },
        ],
      },
    };
  if (base === view.draft || call.revert !== null) return { ok: true, call, input, notes: [] };
  const m = mappingOf(view, base);
  const sent: Sent = { call, input, wire: wireAt(m, call, input) };
  const ops: SheetOp[] = [];
  for (const op of call.batch.ops) {
    const at = resolveOp(m, sent, op);
    const r = "code" in at ? at : forwardOp({ view, base }, at);
    if ("code" in r) return { ok: false, reason: r, input: sent.wire };
    ops.push(r);
  }
  const batch = { ...call.batch, base: view.draft, ops };
  return {
    ok: true,
    call: { ...call, batch },
    input: sent.wire ?? { ...input, base: view.draft },
    notes: m.notes,
  };
}
