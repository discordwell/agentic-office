// A save's calls as one batch of the core. A call sent on its own is a pass over the whole book: the kernel applies
// it, writes the book, reads it back and checks its effect. So the kernel parses each call as its write tool does,
// and the ops of all of them go as one batch at the folder's draft: the book is worked out, read back and checked
// once. The batch is all or none, so a refusal is laid on the line it names, which is refused with its reason, as is
// every other cell line of its call that the core refuses, and the rest go again. A call that only clashes with
// another of the batch (two writes of one cell) goes in the next batch, after the other; first in its batch, it
// clashes with itself and has none to go after, so it is laid as any refusal is. One whose refusal names no line is
// sent alone, before the rest of its batch goes again: sent after it, it would meet the batch's own writes on its
// cells, a look given them, as cells changed since the folder's draft.
import type { RefusalReason } from "@agentic-office/contracts";
import { readsSheet, withMore, type Call, type Item, type SheetEdit } from "@agentic-office/service/ao/xlsx";
import {
  formatA1,
  parseA1,
  type Area,
  type DraftRev,
  type FileId,
  type SheetOp,
} from "@agentic-office/types";
import { writing } from "../save-stopped.ts";
import { linesOf } from "./being-written.ts";
import type { SheetTurn } from "./engine.ts";
import { appliedEdits } from "./apart.ts";
import { divided, itemNamed, sheetNamed } from "./named.ts";
import { inputOf, sendAlone, type Pace, type Sent } from "./send.ts";

/** A call as the kernel parsed it: its ops, in the order its items gave them. */
interface Part {
  readonly call: Call;
  readonly ops: readonly SheetOp[];
}

type Refusals = Sent["refused"][number][];

/** The call's ops. A line whose parse is refused is refused, and the rest of the call parsed again, as sendAlone does. */
async function partsOf(t: SheetTurn, base: number, call: Call, refused: Refusals): Promise<Part[]> {
  if (call.tool === "batch") return [{ call, ops: call.items.flatMap((i) => i.op ?? []) }];
  const tool = call.tool;
  const out: Part[] = [];
  const queue: (readonly Item[])[] = [call.items];
  for (let items = queue.shift(); items !== undefined; items = queue.shift()) {
    const part = { ...call, items };
    const b = await writing(() => linesOf(items.map((i) => i.edit)), () => t.s.parse(tool, inputOf(part, base), t.call()));
    if (!("outcome" in b)) {
      out.push({ call: part, ops: withMore(b.ops, items) });
      continue;
    }
    const parts = divided(call, items, itemNamed(b.reason, items), b.reason);
    refused.push(...parts.out.map((i) => ({ edit: i.edit, reason: b.reason })));
    queue.unshift(...parts.again);
  }
  return out;
}

/** The core's words for a cell two ops of a batch write, or a line written and deleted in one batch. */
const CLASH = new Set([
  "each cell written once in a call",
  "the write and the delete in two calls",
]);
const clashes = (r: RefusalReason): boolean =>
  r.code === "invalid_input" && r.issues.some((i) => CLASH.has(i.expected));

const ONE_FOR_ONE: ReadonlySet<Call["tool"]> = new Set(["batch", "sheet.chart", "sheet.tabs"]);

/** The items of a part its op `k` was made of. A format call's notes are an op of their own beside its looks. */
function itemsOfOp(p: Part, k: number): readonly Item[] {
  const items = p.call.items;
  if (ONE_FOR_ONE.has(p.call.tool)) return items.slice(k, k + 1);
  if (p.ops.length === 1) return items;
  return items.filter((i) => (i.field === "notes") === (p.ops[k]?.op === "set_notes"));
}

/** The part a refused op came from, its place there, and the item the refusal names; null when it names no part. */
function blamed(
  r: RefusalReason,
  op: number | null,
  parts: readonly Part[],
): { readonly part: number; readonly op?: number; readonly item: number | null } | null {
  let first = 0;
  for (const [k, p] of parts.entries()) {
    if (op !== null && op < first + p.ops.length) {
      const items = p.call.items;
      // The items of a batch, a chart call and a call of sheet ops are its ops one for one: the op refused is its line.
      if (ONE_FOR_ONE.has(p.call.tool))
        return { part: k, op: op - first, item: op - first };
      return { part: k, op: op - first, item: items.length === 1 ? 0 : itemNamed(r, items) };
    }
    first += p.ops.length;
  }
  if (op !== null) return null;
  // A refusal of the whole batch, a circular formula's: the line whose cell it names, on the sheet it names.
  const sheet = sheetNamed(r);
  const all = parts.flatMap((p, k) =>
    sheet !== null && p.call.sheet !== sheet
      ? []
      : p.call.items.map((of, i) => ({ part: k, item: i, of })),
  );
  const n =
    all.length === 1
      ? 0
      : itemNamed(
          r,
          all.map((x) => x.of),
        );
  return n === null ? null : (all[n] ?? null);
}

/** The cells an item writes, by the cell or range its wire names. */
function cellsOf(i: Item | undefined): Area | null {
  const at = i?.wire["at"] ?? i?.wire["range"];
  const p = typeof at === "string" ? parseA1(at) : null;
  return p?.ok === true ? p.range : null;
}

/** A call's clash with itself in the lines' words: the cells of item `k` an earlier item's line writes too. */
function itself(r: RefusalReason, items: readonly Item[], k: number): RefusalReason {
  const mine = cellsOf(items[k]);
  for (const other of items.slice(0, k)) {
    const o = cellsOf(other);
    if (mine === null || o === null) continue;
    const both = {
      top: Math.max(mine.top, o.top),
      bottom: Math.min(mine.bottom, o.bottom),
      left: Math.max(mine.left, o.left),
      right: Math.min(mine.right, o.right),
    };
    if (both.top > both.bottom || both.left > both.right) continue;
    const problem = `line ${other.edit.from.lines[0] ?? 0} writes ${formatA1(both, null)} too`;
    return {
      code: "invalid_input",
      issues: [{ path: "cells", problem, expected: "give each cell one line", didYouMean: null }],
    };
  }
  return r;
}

interface Batch {
  parts: Part[];
  readonly carry: Call[];
  readonly alone: Call[];
}

/** What the core refuses of a batch: its first refusal, and those of the same op's further items. */
interface Answered {
  readonly reason: RefusalReason;
  readonly op: number | null;
  readonly also: readonly RefusalReason[];
}

/**
 * The cells of `items` the core refused beside the one it named first, each with its own reason, so that they are left
 * out with it and not found one a pass. One that names no cell, or clashes, waits for a pass of its own.
 */
function furtherRefused(also: readonly RefusalReason[], items: readonly Item[], first: number): Map<Item, RefusalReason> {
  const out = new Map<Item, RefusalReason>();
  const named = (r: RefusalReason): Item | undefined => {
    // A sheet the book lacks is every cell's that reads it, and the refusal names no cell: the next of them.
    if (r.code === "sheet_not_found")
      return items.find((x, k) => k !== first && !out.has(x) && readsSheet(x, r.sheet));
    const k = clashes(r) ? null : itemNamed(r, items);
    return k === null || k === first ? undefined : items[k];
  };
  for (const r of also) {
    const one = named(r);
    if (one?.edit.kind === "set" && !out.has(one)) out.set(one, r);
  }
  return out;
}

/**
 * One answer laid on the batch: the lines refused, or the call moved to the next batch or sent alone. An op that asks
 * for what is there already leaves its lines alone out: the other lines of its call go again.
 */
async function laid(
  t: SheetTurn,
  base: number,
  b: Batch,
  r: Answered,
  refused: Refusals,
  same: SheetEdit[],
): Promise<void> {
  const at = blamed(r.reason, r.op, b.parts);
  if (at === null) {
    b.alone.push(...b.parts.map((p) => p.call));
    b.parts = [];
    return;
  }
  const part = b.parts[at.part];
  if (part === undefined) return;
  const [before, after] = [b.parts.slice(0, at.part), b.parts.slice(at.part + 1)];
  b.parts = [...before, ...after];
  // The rest keeps its place: a look of a later call goes onto what this call writes.
  const goesOn = async (rest: readonly Item[]): Promise<void> => {
    const again = rest.length === 0 ? [] : await partsOf(t, base, { ...part.call, items: rest }, refused);
    b.parts = [...before, ...again, ...after];
  };
  if (r.reason.code === "no_change") {
    const held = new Set(at.op === undefined ? part.call.items : itemsOfOp(part, at.op));
    same.push(...[...held].map((i) => i.edit));
    return goesOn(part.call.items.filter((i) => !held.has(i)));
  }
  if (clashes(r.reason) && at.part > 0) b.carry.push(part.call);
  else if (at.item === null) b.alone.push(part.call);
  else {
    const why = clashes(r.reason) ? itself(r.reason, part.call.items, at.item) : r.reason;
    const parts = divided(part.call, part.call.items, at.item, why);
    const further = furtherRefused(r.also, part.call.items, at.item);
    refused.push(...parts.out.map((i) => ({ edit: i.edit, reason: why })));
    refused.push(...[...further].map(([i, reason]) => ({ edit: i.edit, reason })));
    await goesOn(parts.again.flat().filter((i) => !further.has(i)));
  }
}

/** The calls sent as few batches as they allow, each pass while `pace` lets it go; `late`: the calls it did not. */
export async function sendWhole(
  t: SheetTurn,
  file: FileId,
  base: number,
  calls: readonly Call[],
  pace: Pace,
): Promise<{ readonly sent: Sent; readonly late: readonly Call[] }> {
  const applied: Sent["applied"][number][] = [];
  const refused: Refusals = [];
  const same: SheetEdit[] = [];
  const late: Call[] = [];
  const alone: Call[] = [];
  const goAlone = async (): Promise<void> => {
    for (let c = alone.shift(); c !== undefined; c = alone.shift()) {
      const r = await sendAlone(t, file, base, c, pace);
      applied.push(...r.sent.applied);
      refused.push(...r.sent.refused);
      same.push(...r.sent.same);
      late.push(...r.late);
    }
  };
  let queue = [...calls];
  while (queue.length > 0) {
    const b: Batch = { parts: [], carry: [], alone };
    for (const c of queue) b.parts.push(...(await partsOf(t, base, c, refused)));
    while (b.parts.length > 0 && pace.go()) {
      const ops = b.parts.flatMap((p) => p.ops);
      const edits = b.parts.flatMap((p) => p.call.items.map((i) => i.edit));
      const r = await pace.time(() =>
        writing(() => linesOf(edits), () => t.s.apply(file, { base: base as DraftRev, ops }, t.call())),
      );
      if (r.result.outcome === "applied") {
        applied.push({
          ...appliedEdits(b.parts.flatMap((p) => p.call.items)),
          result: r.result,
        });
        b.parts = [];
      } else {
        await laid(t, base, b, { reason: r.result.reason, op: r.op, also: r.also ?? [] }, refused, same);
        await goAlone();
      }
    }
    const cut = b.parts.length > 0;
    if (cut) late.push(...b.parts.map((p) => p.call), ...b.carry);
    queue = cut ? [] : b.carry;
  }
  await goAlone();
  return { sent: { applied, refused, said: [], same }, late };
}
