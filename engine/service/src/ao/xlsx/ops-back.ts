// The numbers a save's inserts and deletes give a sheet's rows, or its columns, read back: which one laid out, or which
// new one, a number names once the save is done, and a formula written in those numbers in the folder's.
import type { Under } from "./edits.ts";
import { anchored, insertBefore, mapped, type Moving } from "./changed.ts";
import { shifted } from "./either-way.ts";

type Insert = Extract<Moving, { kind: "insert" }>;

const isInsert = (o: Moving): o is Insert => o.kind === "insert";

type Axis = Under["axis"];

/** A new line: the insert that adds it, and its number under that insert's line. */
export interface Fresh {
  readonly under: Under;
  readonly n: number;
}

export interface Back {
  /** The line laid out that the save leaves at line `n`; null when that is a new one. */
  readonly laid: (n: number) => number | null;
  /** The new line the save leaves at line `n`, or null. */
  readonly fresh: (n: number) => Fresh | null;
  /** A formula in the numbers the save leaves as the folder's numbers give it; null when it names a new line. */
  readonly formula: (f: string) => string | null;
  /** The same of a formula on the lines `u` adds, which it may name by their own numbers; null when it cannot be said. */
  readonly newFormula: (f: string, u: Under) => string | null;
}

/** The first lines of the stretches the ops move as one, from line 1. */
function stretches(ops: readonly Moving[], axis: Axis): number[] {
  const from = ops.flatMap((o) => {
    if ((o.kind !== "insert" && o.kind !== "delete") || o.axis !== axis) return [];
    return o.kind === "insert" ? [insertBefore(o, ops)] : [o.first, o.last + 1];
  });
  return [...new Set([1, ...from])].toSorted((a, b) => a - b);
}

/** `ops` are the file's inserts and deletes, all at the layout. */
export function backOf(ops: readonly Moving[], sheet: string, axis: Axis): Back {
  const parts = stretches(ops, axis).map((first, k, all) => ({
    first,
    end: all[k + 1] ?? Infinity,
    now: mapped(first, axis, ops),
  }));
  const inserts = ops
    .filter(isInsert)
    .flatMap((o) => (o.axis === axis ? [{ o, at: anchored(o.after, axis, ops) }] : []));
  // The save's inserts taken out again and its deleted lines put back, each at the lines the save leaves.
  const undone = (own: Under | null) => ops.flatMap((o): Moving[] => {
    if (o.kind === "insert") {
      if (o.axis === own?.axis && o.after === own.after) return [];
      const at = anchored(o.after, o.axis, ops);
      return [{ kind: "delete", axis: o.axis, first: at + 1, last: at + o.count }];
    }
    if (o.kind !== "delete") return [];
    const after = anchored(o.last, o.axis, ops);
    return [{ kind: "insert", axis: o.axis, after, count: o.last - o.first + 1 }];
  });
  return {
    laid: (n) => {
      for (const p of parts) {
        const was = p.now === null ? null : p.first + n - p.now;
        if (was !== null && was >= p.first && was < p.end) return was;
      }
      return null;
    },
    fresh: (n) => {
      const i = inserts.find(({ o, at }) => n > at && n <= at + o.count);
      if (i === undefined) return null;
      const { after } = i.o;
      return { under: { axis, after }, n: after + n - i.at };
    },
    formula: shifted(undone(null), sheet),
    newFormula: (f, u) => {
      const text = shifted(undone(u), sheet)(f);
      const count = inserts.find(({ o }) => o.after === u.after)?.o.count ?? 0;
      // Under its insert line a number past the new lines' names a line as laid out, which this one does not.
      const past = { kind: "insert", axis: u.axis, after: u.after + count, count: 1 } as const;
      return text !== null && shifted([past], sheet)(text) === text ? text : null;
    },
  };
}
