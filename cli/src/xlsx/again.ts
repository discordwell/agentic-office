// A save's writes after its inserts: the formulas it wrote that name the lines it inserted, written again as written,
// the cells and notes of the new lines, written where the inserts made them, and the looks over the lines they add,
// as one more core batch (whole.ts).
import type { RefusalReason } from "@agentic-office/contracts";
import type { WorkbookModel } from "@agentic-office/service/core/sml";
import {
  CELLS,
  chunks,
  formatCalls,
  goesLate,
  item,
  newLine,
  newLineFormula,
  placed,
  writtenAgain,
  type Call,
  type Item,
  type NewCell,
  type SheetEdit,
} from "@agentic-office/service/ao/xlsx";
import { columnLetters, formatA1, parseA1, type FileId } from "@agentic-office/types";
import type { SheetTurn } from "./engine.ts";
import type { Sent } from "./send.ts";
import { ALWAYS, sendWhole } from "./whole.ts";

type New = Extract<SheetEdit, { kind: "set" | "note" }>;

/** A new line's cell where the save leaves it; null when a delete of the same save takes its column or row. */
function placedAt(e: New, lines: readonly SheetEdit[]): string | null {
  const p = parseA1(e.at);
  if (!p.ok) return null;
  const row = placed(p.range.top, "rows", e, lines);
  const col = placed(p.range.left, "cols", e, lines);
  return row === null || col === null
    ? null
    : formatA1({ top: row, left: col, bottom: row, right: col }, null);
}

/** Why a new line's cell is not written in a column, or a new column's in a row, that the same save deletes. */
function inDeleted(e: New): RefusalReason {
  const p = parseA1(e.at);
  const rows = e.under?.axis === "rows";
  const line = !p.ok ? e.at : rows ? `column ${columnLetters(p.range.left)}` : `row ${p.range.top}`;
  return {
    code: "invalid_input",
    issues: [
      {
        path: "cells",
        problem: `${line} is one this save deletes`,
        expected: `keep ${line}, or write the cell in a ${rows ? "column" : "row"} the save keeps`,
        didYouMean: null,
      },
    ],
  };
}

const typesFormula = (e: New): e is NewCell =>
  e.kind === "set" && typeof e.value === "string" && e.value.startsWith("=");

/**
 * What the save's writes so far left in each cell, its formula or else the value it shows, by sheet and address as the
 * inserts leave them. A new line's cell holds only what its insert put there: a new row's column fill, a new column's
 * formula or header.
 */
function filledBy(sent: Sent): Map<string, string> {
  const out = new Map<string, string>();
  for (const c of sent.applied.flatMap((a) => a.result.cells)) {
    const p = parseA1(c.at);
    if (!p.ok || p.sheet === null) continue;
    out.set(`${p.sheet.toLowerCase()}!${formatA1(p.range, null)}`, c.after.formula ?? c.after.shown);
  }
  return out;
}

/**
 * A new line's cell or note as the item that writes it at `at` over what the insert filled there, `filled`, a
 * formula's references as the save leaves them, and what the receipt says of a reference that could have meant other
 * cells; or why its formula is not written.
 */
function newItem(
  model: WorkbookModel,
  e: New,
  [at, filled]: readonly [string, string | undefined],
  moves: readonly SheetEdit[],
): { item: Item; said: readonly string[] } | RefusalReason {
  if (e.kind === "note") return { item: item(e, "notes", { at, text: e.text }), said: [] };
  const f = typesFormula(e) ? newLineFormula(model, moves, e, at) : null;
  if (f?.kind === "deleted")
    return {
      code: "invalid_input",
      issues: [{ path: "cells", problem: f.problem, expected: f.expected, didYouMean: null }],
    };
  const value = f?.formula ?? e.value;
  const wire = {
    at,
    value,
    ...(filled === undefined ? {} : { expect: filled }),
    ...(e.departure ? { departure: true } : {}),
  };
  return { item: item(e, "cells", wire), said: f?.said ?? [] };
}

/**
 * The cells and notes of the lines inserts added, each where the save leaves it. One whose insert was refused is
 * refused for the same reason, and the receipt quotes its line to write again.
 */
function newLines(
  model: WorkbookModel,
  edits: readonly SheetEdit[],
  sent: Sent,
): Pick<Sent, "refused" | "said"> & { calls: Call[] } {
  const applied = sent.applied.flatMap((a) => a.edits);
  const moves = applied.filter((x) => x.kind === "insert" || x.kind === "delete");
  const refused: Sent["refused"][number][] = [];
  const said: string[] = [];
  const filled = filledBy(sent);
  const cells = new Map<string, Item[]>();
  const notes = new Map<string, Item[]>();
  for (const e of edits.filter(newLine)) {
    const u = e.under;
    const ofIt = (x: SheetEdit): boolean =>
      x.kind === "insert" && x.sheet === e.sheet && x.axis === u?.axis && x.after === u.after;
    const no = sent.refused.find((r) => ofIt(r.edit));
    if (u === undefined || no !== undefined || !applied.some(ofIt)) {
      if (no !== undefined) refused.push({ edit: e, reason: no.reason });
      continue;
    }
    const at = placedAt(
      e,
      moves.filter((x) => "sheet" in x && x.sheet === e.sheet),
    );
    if (at === null) {
      refused.push({ edit: e, reason: inDeleted(e) });
      continue;
    }
    const into = e.kind === "note" ? notes : cells;
    const made = newItem(model, e, [at, filled.get(`${e.sheet.toLowerCase()}!${at}`)], moves);
    if ("code" in made) {
      refused.push({ edit: e, reason: made });
      continue;
    }
    into.set(e.sheet, [...(into.get(e.sheet) ?? []), made.item]);
    said.push(...made.said);
  }
  const calls = [
    ...[...cells].flatMap(([sheet, items]) => chunks("sheet.set", sheet, items, CELLS)),
    ...[...notes].flatMap(([sheet, items]) => chunks("sheet.format", sheet, items, CELLS, 100)),
  ];
  return { calls, refused, said };
}

/**
 * The looks over lines the inserts add, by their ranges as the inserts leave each sheet. One on a sheet whose insert
 * was refused is refused for the same reason, as its range names lines the sheet does not have.
 */
function lateLooks(
  model: WorkbookModel,
  edits: readonly SheetEdit[],
  sent: Sent,
): Pick<Sent, "refused"> & { calls: Call[] } {
  const inserts = sent.applied.flatMap((a) => a.edits).filter((x) => x.kind === "insert");
  const refused: Sent["refused"][number][] = [];
  const looks = new Map<string, SheetEdit[]>();
  for (const e of edits) {
    if (e.kind !== "look" || e.late !== true) continue;
    const no = sent.refused.find((r) => r.edit.kind === "insert" && r.edit.sheet === e.sheet);
    if (no !== undefined) refused.push({ edit: e, reason: no.reason });
    else looks.set(e.sheet, [...(looks.get(e.sheet) ?? []), e]);
  }
  const calls = [...looks].flatMap(([sheet, xs]) =>
    formatCalls(model, sheet, [...inserts.filter((x) => x.sheet === sheet), ...xs], true),
  );
  return { calls, refused };
}

/**
 * After the inserts, the formulas the save wrote that name the lines it inserted, written again as written; their
 * applied calls carry no edit of their own, so the receipt names each written line once, and says why. The cells and
 * notes of the new lines go then too, and the receipt names each.
 */
export async function sendAgain(
  t: SheetTurn,
  file: FileId,
  model: WorkbookModel,
  edits: readonly SheetEdit[],
  sent: Sent,
): Promise<Sent> {
  const again = writtenAgain(
    model,
    sent.applied.flatMap((a) => a.edits),
  );
  const fresh = newLines(model, edits, sent);
  const looks = lateLooks(model, edits, sent);
  const calls = [...again.calls, ...fresh.calls, ...looks.calls];
  const draft = sent.applied.at(-1)?.result.draft.after;
  const was = { ...sent, refused: [...sent.refused, ...fresh.refused, ...looks.refused] };
  if (calls.length === 0 || draft === undefined) return was;
  const more = await sendWhole(t, file, draft, calls, ALWAYS);
  return {
    applied: [
      ...sent.applied,
      ...more.sent.applied.map((a) => ({ edits: a.edits.filter(goesLate), result: a.result })),
    ],
    refused: [...was.refused, ...more.sent.refused],
    said: [...sent.said, ...again.said, ...fresh.said],
    same: [...sent.same, ...more.sent.same],
  };
}
