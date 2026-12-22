// A save's writes after its inserts: the formulas it wrote that name the lines it inserted, written again as written,
// the cells and notes of the new lines, written where the inserts made them, and the looks and rules over the lines they
// add, as one more core batch (whole.ts).
import type { RefusalReason } from "@agentic-office/contracts";
import { shownFormula, translateFormula } from "@agentic-office/service/core/formula";
import type { SheetModel, WorkbookModel } from "@agentic-office/service/core/sml";
import {
  CELLS,
  chunks,
  formatCalls,
  linkLook,
  goesLate,
  item,
  newLine,
  newLineFormula,
  nthLeft,
  placed,
  ruleFrom,
  runOf,
  writtenAgain,
  type Call,
  type Item,
  type NewCell,
  type SheetEdit,
} from "@agentic-office/service/ao/xlsx";
import { columnLetters, formatA1, parseA1, type Area, type FileId, type SheetKey, type ValueInput } from "@agentic-office/types";
import { afterRenames } from "./after-renames.ts";
import { cellsApart, together } from "./apart.ts";
import type { SheetTurn } from "./engine.ts";
import { ALWAYS, mergeCalls, ruleCalls, type Sent } from "./send.ts";
import { sendWhole } from "./whole.ts";
import { withKey } from "./within.ts";

type New = Extract<SheetEdit, { kind: "set" | "note" }>;

/** A new line's cell where the save leaves it; null when a delete of the same save takes its column or row. */
export function placedAt(e: New, lines: readonly SheetEdit[]): string | null {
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

/**
 * What a cell holds in `book`, the workbook as the save's writes so far left it: its formula or its value. A new line's
 * cell holds only what its insert put there: a new row's column fill, a new column's formula or header.
 */
function heldAt(book: WorkbookModel | null, sheet: string, at: string): ValueInput | undefined {
  const p = parseA1(at);
  const s = book?.sheets.find((x) => x.name === sheet);
  const c = p.ok ? s?.cells.get(p.range.top, p.range.left) : undefined;
  if (c === undefined) return undefined;
  if (c.formula !== null) return `=${shownFormula(c.formula.stored)}`;
  switch (c.input.kind) {
    case "number":
      return c.input.n;
    case "text":
      return c.input.s;
    case "bool":
      return c.input.b;
    default:
      return undefined;
  }
}

const typesFormula = (e: New): e is NewCell =>
  e.kind === "set" && typeof e.value === "string" && e.value.startsWith("=");

/**
 * What the save's writes so far left in each cell they wrote, its formula or else the value it shows, by sheet and
 * address as the inserts leave them; a total an insert grew over its rows holds the formula it grew to.
 */
function filledBy(sent: Sent): Map<string, string> {
  const out = new Map<string, string>();
  for (const c of sent.applied.flatMap((a) => a.result.cells)) {
    const p = parseA1(c.at);
    if (!p.ok || p.sheet === null) continue;
    out.set(`${p.sheet.toLowerCase()}!${formatA1(p.range, null)}`, c.after.formula ?? c.after.shown);
  }
  for (const w of sent.applied.flatMap((a) => a.result.structure).flatMap((s) => s.widened)) {
    const p = parseA1(w.at);
    if (p.ok && p.sheet !== null) out.set(`${p.sheet.toLowerCase()}!${formatA1(p.range, null)}`, w.to);
  }
  return out;
}

/** The first cell of the range line a new column's cell is filled down from, and where the save leaves it. */
function topOf(e: New, moves: readonly SheetEdit[]): { readonly e: NewCell; readonly at: string } | null {
  if (e.kind !== "set" || e.down === undefined || e.under === undefined) return null;
  const { axis, after } = e.under;
  const top = { ...e, at: e.down.at, value: e.down.formula, under: { axis, after } };
  const at = placedAt(top, moves.filter((x) => "sheet" in x && x.sheet === e.sheet));
  return at === null ? null : { e: top, at };
}

/** A formula of cell `from` as a fill writes it in cell `to`. */
function filledDown(formula: string, from: string, to: string): string {
  const [a, b] = [parseA1(from), parseA1(to)];
  if (!a.ok || !b.ok) return formula;
  const pos = (r: Area): { row: number; col: number } => ({ row: r.top, col: r.left });
  const moved = translateFormula(formula.replace(/^=/u, ""), pos(a.range), pos(b.range));
  return moved === null ? formula : `=${moved.text}`;
}

/**
 * A new line's cell or note as the item that writes it at `at` over what the insert filled there, `filled`, a
 * formula's references as the save leaves them, and what the receipt says of a reference that could have meant other
 * cells; or why its formula is not written.
 */
function newItem(
  model: WorkbookModel,
  e: New,
  [at, filled]: readonly [string, ValueInput | undefined],
  moves: readonly SheetEdit[],
): { item: Item; value: ValueInput; said: readonly string[] } | RefusalReason {
  if (e.kind === "note") return { item: item(e, "notes", { at, text: e.text }), value: e.text, said: [] };
  const first = topOf(e, moves);
  const from = first ?? { e, at };
  const f = e.left !== true && typesFormula(from.e) ? newLineFormula(model, moves, from.e, from.at, runOf(from.e)) : null;
  if (f?.kind === "deleted")
    return {
      code: "invalid_input",
      issues: [{ path: "cells", problem: f.problem, expected: f.expected, didYouMean: null }],
    };
  const written = f?.formula ?? e.value;
  const value = first === null || typeof written !== "string" ? written : filledDown(written, first.at, at);
  const expect = filled ?? e.expect ?? undefined;
  const wire = {
    at,
    value,
    ...(expect === undefined ? {} : { expect }),
    ...(e.departure ? { departure: true } : {}),
  };
  return { item: item(e, "cells", wire), value, said: at === from.at ? (f?.said ?? []) : [] };
}

/**
 * The cells and notes of the lines inserts added, each where the save leaves it. One whose insert was refused is
 * refused for the same reason, and the receipt quotes its line to write again.
 */
function newLines(
  model: WorkbookModel,
  edits: readonly SheetEdit[],
  sent: Sent,
  book: WorkbookModel | null,
): Pick<Sent, "refused" | "said"> & { calls: Call[]; held: SheetEdit[] } {
  const applied = sent.applied.flatMap((a) => a.edits);
  const moves = applied.filter((x) => x.kind === "insert" || x.kind === "delete");
  const refused: Sent["refused"][number][] = [];
  const said: string[] = [];
  const held: SheetEdit[] = [];
  const filled = filledBy(sent);
  const cells = new Map<string, Item[]>();
  const notes = new Map<string, Item[]>();
  for (const e of edits.filter(newLine)) {
    const u = e.under;
    const left = e.kind === "set" && e.left === true;
    const ofIt = (x: SheetEdit): boolean =>
      x.kind === "insert" && x.sheet === e.sheet && (left || (x.axis === u?.axis && x.after === u.after));
    const no = sent.refused.find((r) => ofIt(r.edit));
    if (no !== undefined || !applied.some(ofIt)) {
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
    const holds = left ? filled.get(`${e.sheet.toLowerCase()}!${at}`) : heldAt(book, e.sheet, at);
    // The insert grew the total over its rows, as its line has it.
    if (left && holds === e.value) continue;
    const made = newItem(model, e, [at, holds], moves);
    if ("code" in made) {
      refused.push({ edit: e, reason: made });
      continue;
    }
    // The insert put there what the cell's line types, as a row that takes its column's formula does.
    if (e.kind === "set" && e.under?.ranged !== true && made.value === holds) {
      held.push(e);
      continue;
    }
    const inked = e.kind === "note" ? linkLook(book ?? model, [], e, at) : [];
    into.set(e.sheet, [...(into.get(e.sheet) ?? []), made.item, ...inked]);
    said.push(...made.said);
  }
  const calls = [
    ...[...cells].flatMap(([sheet, items]) => chunks("sheet.set", sheet, items, CELLS)),
    ...[...notes].flatMap(([sheet, items]) => chunks("sheet.format", sheet, items, CELLS, 100)),
  ];
  return { calls, refused, said, held };
}

/**
 * The looks, rules and views over lines the inserts add, by their ranges as the inserts leave each sheet. One on a sheet whose
 * insert was refused is refused for the same reason, as its range names lines the sheet does not have.
 */
async function lateOnes(
  model: WorkbookModel,
  edits: readonly SheetEdit[],
  sent: Sent,
  now: (sheet: SheetKey) => Promise<SheetModel | null>,
): Promise<Pick<Sent, "refused" | "same"> & { calls: Call[] }> {
  const before = sent.applied.flatMap((a) => a.edits);
  const moves = before.filter((x) => x.kind === "insert" || x.kind === "delete");
  const refused: Sent["refused"][number][] = [];
  const late = new Map<string, SheetEdit[]>();
  for (const e of edits) {
    if ((e.kind !== "look" && e.kind !== "rule" && e.kind !== "view") || e.late !== true) continue;
    const no = sent.refused.find((r) => r.edit.kind === "insert" && r.edit.sheet === e.sheet);
    if (no !== undefined) refused.push({ edit: e, reason: no.reason });
    else late.set(e.sheet, [...(late.get(e.sheet) ?? []), e]);
  }
  const same: SheetEdit[] = [];
  const calls: Call[] = [];
  for (const [sheet, xs] of late) {
    const key = model.sheets.find((s) => s.name === sheet)?.key;
    const s = key === undefined || xs.every((x) => x.kind !== "rule") ? null : await now(key);
    const rules = xs.flatMap((x): SheetEdit[] => {
      const from = s === null || x.kind !== "rule" ? null : ruleFrom(x, moves, s);
      if (x.kind === "rule" && from === null) same.push(x);
      return x.kind !== "rule" || from === null ? [] : [{ ...x, rule: { ...x.rule, from, nth: nthLeft(x, before) } }];
    });
    const inserts = moves.filter((x) => x.sheet === sheet && x.kind === "insert");
    const looks = xs.filter((x) => x.kind !== "rule");
    if (key !== undefined) calls.push(...[...ruleCalls(sheet, rules), ...mergeCalls(sheet, rules)].map((c) => withKey(c, key)));
    calls.push(...formatCalls(model, sheet, [...inserts, ...looks], true));
  }
  return { calls, refused, same };
}

/**
 * After the inserts, the formulas the save wrote that name the lines it inserted, written again as written; their
 * applied calls carry no edit of their own, so the receipt names each written line once, and says why. The cells and
 * notes of the new lines go then too, and the receipt names each.
 */
export async function sendAgain(
  t: SheetTurn,
  file: FileId,
  laidOut: WorkbookModel,
  asked: readonly SheetEdit[],
  first: Sent,
): Promise<Sent> {
  const { model, edits, sent, given } = afterRenames(laidOut, [...asked, ...cellsApart(first)], first);
  const again = writtenAgain(
    model,
    sent.applied.flatMap((a) => a.edits),
  );
  const fresh = newLines(model, edits, sent, await t.s.bookNow(file));
  const late = await lateOnes(model, edits, sent, (sheet) => t.s.sheetNow(file, sheet));
  const calls = [...again.calls, ...fresh.calls, ...late.calls];
  const draft = sent.applied.at(-1)?.result.draft.after;
  const was = {
    ...sent,
    refused: [...sent.refused, ...fresh.refused, ...late.refused],
    same: [...sent.same, ...fresh.held, ...late.same],
  };
  if (calls.length === 0 || draft === undefined) return together(given(was));
  const more = await sendWhole(t, file, draft, calls, ALWAYS);
  return together(given({
    applied: [
      ...sent.applied,
      ...more.sent.applied.map((a) => ({ edits: a.edits.filter(goesLate), result: a.result })),
    ],
    refused: [...was.refused, ...more.sent.refused],
    said: [...sent.said, ...again.said, ...fresh.said],
    same: [...was.same, ...more.sent.same],
  }));
}
