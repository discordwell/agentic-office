// The cells of `+ |` rows that go apart from the insert of their rows. A save's inserts and deletes go as one batch, each
// run's cells with its rows, their formulas in the numbers every line of the batch leaves. Where a run of several lines
// is refused for one of its cells, its rows go in without values, and where another insert or delete of the batch is
// refused, so do the rows whose formulas counted on it: each cell then goes as a cell line under an insert line does,
// its formula worked out from what was made, so that one refused costs itself alone.
import { runCell, type Item, type SheetEdit } from "@agentic-office/service/ao/xlsx";
import type { Sent } from "./send.ts";

type Insert = Extract<SheetEdit, { kind: "insert" }>;

/** The insert's item without its values; null for one that has none or went without them already. */
export function withoutValues(i: Item | undefined): Item | null {
  const e = i?.edit;
  if (i?.op?.op !== "insert" || i.apart === true || e?.kind !== "insert") return null;
  if (e.typed === undefined || e.typed.every((row) => Object.keys(row).length === 0)) return null;
  const { values: _, ...op } = i.op;
  return { ...i, op, apart: true };
}

/** An insert or a delete refused, the batch's other items: the rows whose formulas counted on it go apart. */
export const recounted = (gone: SheetEdit, rest: readonly Item[]): readonly Item[] =>
  gone.kind !== "insert" && gone.kind !== "delete"
    ? rest
    : rest.map((i) => (hasFormula(i.edit) ? (withoutValues(i) ?? i) : i));

const hasFormula = (e: SheetEdit): boolean =>
  e.kind === "insert" &&
  (e.typed ?? []).some((row) =>
    Object.values(row).some((x) => typeof x.value === "string" && x.value.startsWith("=")),
  );

/** The edits of `items` as a call that applied them answers, those that went apart named too. */
export function appliedEdits(items: readonly Item[]): Pick<Sent["applied"][number], "edits" | "apart"> {
  const apart = items.flatMap((i) => (i.apart === true ? [i.edit] : []));
  return { edits: items.map((i) => i.edit), ...(apart.length === 0 ? {} : { apart }) };
}

const apartIn = (sent: Sent): Insert[] =>
  sent.applied.flatMap((a) => a.apart ?? []).filter((e) => e.kind === "insert");

/** The cells of the rows that went in without them, still to go, but for those the insert left out itself. */
export const cellsApart = (sent: Sent): SheetEdit[] =>
  apartIn(sent).flatMap((e) =>
    (e.typed ?? []).flatMap((row, k) =>
      Object.entries(row)
        .filter(([col]) => col in (e.values?.[k] ?? {}))
        .map(([col, x]) => runCell(e, k, col, x)),
    ),
  );

/** The answer with each such insert holding the values the save wrote, as if they had gone with it. */
export function together(sent: Sent): Sent {
  const own = (e: SheetEdit): SheetEdit | undefined => (e.kind === "set" ? e.of : undefined);
  const lost = new Map<SheetEdit, Set<string>>();
  for (const { edit } of sent.refused) {
    const e = own(edit);
    if (e !== undefined && edit.kind === "set") lost.set(e, (lost.get(e) ?? new Set()).add(edit.at));
  }
  if (apartIn(sent).length === 0) return sent;
  const kept = (e: SheetEdit): SheetEdit => {
    const out = lost.get(e);
    if (out === undefined || e.kind !== "insert") return e;
    const values = (e.values ?? []).map((row, k) =>
      Object.fromEntries(Object.entries(row).filter(([col]) => !out.has(`${col}${e.after + 1 + k}`))),
    );
    return { ...e, values };
  };
  return {
    ...sent,
    applied: sent.applied.map((a) => ({ ...a, edits: a.edits.filter((e) => own(e) === undefined).map(kept) })),
    same: sent.same.filter((e) => own(e) === undefined),
  };
}
