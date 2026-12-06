// A formula a call carries names cells as they were in draft `base`, as the call's addresses do: it is moved to the
// current draft through every line shift and sheet rename since, as a base formula nobody wrote moves. A reference to
// a line deleted since base refuses the call with target_deleted. A sheet this proposal added keeps its own addresses
// under any base, so its shifts move nothing here. An expect's group pattern, which names its row as {r}, needs no
// move. formulasMoved walks an op's formulas for a replay too (replay.ts).
import type { RefusalReason } from "@agentic-office/contracts";
import {
  quoteSheet,
  type DraftRev,
  type Expect,
  type OpId,
  type SheetKey,
  type SheetOp,
  type ValueInput,
} from "@agentic-office/types";
import { renameSheet, shiftFormula, type SheetOrder } from "../../core/formula/index.ts";
import { uncrossed } from "../../core/refs/restored.ts";
import { addedSince, coordinatesOf, namesAt } from "./names.ts";
import type { SheetView } from "./types.ts";

function orderAt(view: SheetView, draft: DraftRev): SheetOrder {
  const keys = new Map([...namesAt(view, draft)].map(([k, n]) => [n.toLowerCase(), k] as const));
  const tabs = view.state.model.sheets.map((s) => s.key);
  return {
    key: (name) => keys.get(name.toLowerCase()) ?? null,
    position: (key) => {
      const at = tabs.indexOf(key);
      return at < 0 ? null : at;
    },
  };
}

type Gone = { readonly ref: string; readonly op: OpId; readonly draft: DraftRev };
export interface Moved {
  readonly text: string;
  /** The first reference a delete since `from` took, and that delete. */
  readonly gone: Gone | null;
}

/** `body`, a formula without its "=" on sheet `host` as draft `from` names cells, as the current draft names them. */
export function movedSince(view: SheetView, host: SheetKey, body: string, from: DraftRev): Moved {
  const added = addedSince(view, from);
  let text = body;
  let gone: Gone | null = null;
  for (const h of uncrossed(coordinatesOf(view).filter((c) => c.draft > from))) {
    const site = { host, sheets: orderAt(view, (h.draft - 1) as DraftRev) };
    for (const s of h.shifts) {
      if (added.has(s.sheet)) continue;
      const r = shiftFormula(text, site, s);
      if (!r.ok) continue;
      const [first] = r.broken;
      if (first !== undefined && gone === null)
        gone = { ref: first.text, op: s.op, draft: h.draft };
      text = r.text;
    }
    for (const r of h.renames) text = renameSheet(text, r.from, r.to)?.text ?? text;
  }
  return { text, gone };
}

const isFormula = (v: unknown): v is string =>
  typeof v === "string" && v.startsWith("=") && !v.includes("{r}");

/** One formula's body, without its "=", on sheet `host` moved; null when it loses a reference. */
export type FormulaMove = (host: SheetKey, body: string) => string | null;

class Lost extends Error {}
/** The base rule's loss: the reference a delete since base took, on its sheet. */
class Deleted extends Lost {
  readonly gone: Gone;
  readonly host: SheetKey;
  constructor(gone: Gone, host: SheetKey) {
    super(gone.ref);
    this.gone = gone;
    this.host = host;
  }
}

/** Each formula in a value, a row of values or an expect moved; Lost when one loses a reference. */
function each<T>(move: FormulaMove, host: SheetKey, v: T): T {
  if (Array.isArray(v)) return v.map((x: unknown) => each(move, host, x)) as T;
  if (!isFormula(v)) return v;
  const text = move(host, v.slice(1));
  if (text === null) throw new Lost();
  return `=${text}` as T;
}

/** An expect: a formula that loses a reference stays as sent, and the expect guard decides. */
function expectOf(move: FormulaMove, host: SheetKey, e: Expect | undefined): Expect | undefined {
  try {
    return each(move, host, e);
  } catch (x) {
    if (x instanceof Lost) return e;
    throw x;
  }
}

function moveOp(move: FormulaMove, op: SheetOp): SheetOp {
  if (op.op === "set_cells")
    return {
      ...op,
      items: op.items.map((i) => {
        const host = i.at.sheet;
        const expect = expectOf(move, host, i.expect);
        return {
          ...i,
          ...(i.value === undefined ? {} : { value: each(move, host, i.value) }),
          ...(i.values === undefined ? {} : { values: each(move, host, i.values) }),
          ...(expect === undefined ? {} : { expect }),
        };
      }),
    };
  if (op.op === "fill")
    return {
      ...op,
      fills: op.fills.map((f) => {
        const host = f.range.sheet;
        const expect = expectOf(move, host, f.expect);
        return {
          ...f,
          ...(f.formula === undefined ? {} : { formula: each(move, host, f.formula) }),
          ...(expect === undefined ? {} : { expect }),
        };
      }),
    };
  if (op.op !== "insert") return op;
  const row = (r: Readonly<Record<number, ValueInput>>) =>
    Object.fromEntries(Object.entries(r).map(([c, v]) => [c, each(move, op.sheet, v)]));
  return {
    ...op,
    ...(op.values === undefined ? {} : { values: op.values.map(row) }),
    ...(op.formula === undefined ? {} : { formula: each(move, op.sheet, op.formula) }),
  };
}

/** The op with every formula it carries moved, each expect's included; null when a value's formula loses a
 * reference. */
export function formulasMoved(op: SheetOp, move: FormulaMove): SheetOp | null {
  try {
    return moveOp(move, op);
  } catch (x) {
    if (x instanceof Lost) return null;
    throw x;
  }
}

export interface Forward {
  readonly view: SheetView;
  readonly base: DraftRev;
}

/** The base rule's move: a reference a delete since base took is Deleted, which names it and its sheet. */
const baseMove =
  (f: Forward): FormulaMove =>
  (host, body) => {
    const m = movedSince(f.view, host, body, f.base);
    if (m.gone !== null) throw new Deleted(m.gone, host);
    return m.text;
  };

/** The op with every formula it carries moved from draft base to the current draft. */
export function forwardOp(f: Forward, op: SheetOp): SheetOp | RefusalReason {
  try {
    return moveOp(baseMove(f), op);
  } catch (x) {
    if (!(x instanceof Deleted)) throw x;
    const sheet = quoteSheet(namesAt(f.view, f.base).get(x.host) ?? String(x.host));
    return {
      code: "target_deleted",
      at: x.gone.ref.includes("!") ? x.gone.ref : `${sheet}!${x.gone.ref}`,
      byOp: x.gone.op,
      inDraft: x.gone.draft,
    };
  }
}

/** A wire value, its formulas moved; null when one reads a line deleted since base. */
export function forwardValue(
  f: Forward,
  host: SheetKey,
  v: unknown,
): { readonly value: unknown } | null {
  try {
    return { value: each(baseMove(f), host, v) };
  } catch (x) {
    if (x instanceof Lost) return null;
    throw x;
  }
}

/** An expect, each formula in it moved; one that reads a deleted line stays as sent, and its guard decides. */
export function forwardExpect(
  f: Forward,
  host: SheetKey,
  e: Expect | undefined,
): Expect | undefined {
  return expectOf(baseMove(f), host, e);
}
