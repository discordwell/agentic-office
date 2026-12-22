// The receipt's word on each colour rule a save made or gave other words, read from the saved workbook: which of its
// cells it colours now, those it colours only as an empty cell counts as 0, a cell its test reads that is empty or that
// every row is held against, and the sheet's other rules on its cells with which of them goes first.
import type { Calculator, OpenDocument } from "@agentic-office/contracts";
import { columnLetters, formatA1, type Area, type CellAt } from "@agentic-office/types";
import { rulesLit, type RuleLit } from "../../core/calc/rule-lit.ts";
import { tokenizeFormula } from "../../core/formula/index.ts";
import { isFilled, valueOf } from "../../core/regions/index.ts";
import type { ConditionalFormat, SheetModel, WorkbookModel } from "../../core/sml/index.ts";
import type { SheetEdit } from "./edits.ts";
import { areasText, formulasOf, heldRules, type HeldRule } from "./rules-held.ts";

/** Cells or rows a line names at most. */
const NAMED = 4;
/** Other rules on the same cells a line names at most. */
const BESIDE = 2;
/** Rows looked down for a value a test reads. */
const LOOKED = 2_000;

const meets = (a: readonly Area[], b: readonly Area[]): boolean =>
  a.some((x) =>
    b.some((y) => x.left <= y.right && y.left <= x.right && x.top <= y.bottom && y.top <= x.bottom),
  );
const cellsIn = (areas: readonly Area[]): number =>
  areas.reduce((n, a) => n + (a.bottom - a.top + 1) * (a.right - a.left + 1), 0);
const priorityOf = (c: ConditionalFormat): number => Math.min(...c.rules.map((r) => r.priority));

/** "D3, D5 and D8", or the first few and how many more. */
const listed = (xs: readonly string[]): string =>
  xs.length <= NAMED
    ? xs.join(", ").replace(/, ([^,]*)$/u, " and $1")
    : `${xs.slice(0, NAMED).join(", ")} and ${xs.length - NAMED} more`;

/** The rows the cells fill from side to side of a rule several columns wide; null where one is lit in part. */
function wholeRows(at: readonly Area[], cells: readonly CellAt[]): readonly number[] | null {
  const [a, more] = at;
  if (a === undefined || more !== undefined || a.left === a.right) return null;
  const rows = Map.groupBy(cells, (c) => c.row);
  return [...rows.values()].every((r) => r.length === a.right - a.left + 1) ? [...rows.keys()] : null;
}

/** "colours 3 of its 8 cells now: D3, D5 and D8", or its rows where it colours them whole. */
function countText(at: readonly Area[], cells: readonly CellAt[]): string {
  const rows = wholeRows(at, cells);
  const all = rows === null ? cellsIn(at) : cellsIn(at) / ((at[0]?.right ?? 0) - (at[0]?.left ?? 0) + 1);
  const what = rows === null ? "cells" : "rows";
  const n = rows?.length ?? cells.length;
  if (n === 0) return `colours none of its ${all} ${what} now`;
  if (n === all) return `colours ${n === 1 ? "its one cell" : `all ${all} of its ${what}`} now`;
  const each = rows?.map(String) ?? cells.map((c) => `${columnLetters(c.col)}${c.row}`);
  return `colours ${n} of its ${all} ${what} now: ${listed(each)}`;
}

/** What the rule's looks colour now; null where one of them was not worked out. */
function litText(h: HeldRule, lit: readonly (RuleLit | null)[]): string | null {
  const known = lit.filter((l) => l !== null);
  if (known.length < lit.length) return null;
  const cells = [
    ...new Map(known.flatMap((l) => l.cells).map((c) => [`${c.row},${c.col}`, c])).values(),
  ].toSorted((a, b) => a.row - b.row || a.col - b.col);
  const said = countText(h.rule.at, cells);
  const empty = known.find((l) => l.empty !== null)?.empty;
  if (empty === null || empty === undefined) return said;
  const [who, them] = empty.cells === 1 ? ["1 of them is", "it"] : [`${empty.cells} of them are`, "them"];
  return `${said}; ${who} empty, and an empty cell counts as 0: \`when ${empty.test}\` leaves ${them} out`;
}

/** What a scale or a bar draws: the cells that hold a number. */
function drawnText(h: HeldRule): string {
  const n = h.sheet.cells
    .rowNumbers()
    .flatMap((row) => h.sheet.cells.row(row))
    .filter((c) => {
      const at = { top: c.at.row, bottom: c.at.row, left: c.at.col, right: c.at.col };
      return meets([at], h.rule.at) && valueOf(c)?.kind === "number";
    }).length;
  const all = cellsIn(h.rule.at);
  if (n === 0) return "draws nothing, as none of its cells holds a number";
  return n === all ? `draws on all ${all} of its cells` : `draws on ${n} of its ${all} cells, those that hold a number`;
}

/** Whether the cell, or for a relative row any under it the rule's other rows read, holds something. */
function holds(s: SheetModel, at: { row: number; col: number }, rows: number): boolean {
  for (let k = 0; k < Math.min(rows, LOOKED); k++) {
    const c = s.cells.get(at.row + k, at.col);
    if (c !== undefined && isFilled(c)) return true;
  }
  return false;
}

/** The cells off the rule's own that its tests read: those with no value in any row, and those the save fixed with $. */
function readText(h: HeldRule): string {
  const area = h.rule.at[0];
  if (area === undefined) return "";
  const typed = (h.edit.rule.make ?? [])
    .flatMap((r) => (r?.kind === "look" ? formulasOf(r.test) : []))
    .join(" ");
  const [empty, fixed] = [new Set<string>(), new Set<string>()];
  for (const f of h.tests.flatMap(formulasOf)) {
    const t = tokenizeFormula(f);
    for (const k of t.ok ? t.tokens.list : []) {
      if (k.kind !== "ref" || k.target.kind !== "cell") continue;
      const { row, col } = k.target.a;
      const name = `${columnLetters(col.n)}${row.n}`;
      const shown = `${col.abs ? "$" : ""}${columnLetters(col.n)}${row.abs ? "$" : ""}${row.n}`;
      if (meets([{ top: row.n, bottom: row.n, left: col.n, right: col.n }], h.rule.at)) continue;
      const rows = row.abs ? 1 : area.bottom - area.top + 1;
      if (!holds(h.sheet, { row: row.n, col: col.n }, rows)) empty.add(name);
      else if (row.abs && !typed.includes(shown) && !typed.includes(`${columnLetters(col.n)}$${row.n}`))
        fixed.add(shown);
    }
  }
  return [
    ...(fixed.size === 0 ? [] : [`; every row is held against ${listed([...fixed])}, as only that row has a value there`]),
    ...(empty.size === 0 ? [] : [`; ${listed([...empty])}, which its test reads, ${empty.size === 1 ? "is" : "are"} empty and counts as 0`]),
  ].join("");
}

/** The sheet's other rules on some of the rule's cells, and which goes first. */
function besideText(h: HeldRule): string {
  const others = h.sheet.conditional.filter((c) => c !== h.rule && meets(c.at, h.rule.at));
  if (others.length === 0) return "";
  const side = (c: ConditionalFormat): string => (priorityOf(c) < priorityOf(h.rule) ? "before" : "after");
  const named = others
    .slice(0, BESIDE)
    .map((c) => `\`${c.summary}\` on ${areasText(c.at)}, which goes ${side(c)} it`);
  const more = others.length > BESIDE ? `, and ${others.length - BESIDE} more` : "";
  return `; on the same cells stand ${named.join(", and ")}${more}: where two hold, the colour of the first shows`;
}

/** A line for each colour rule the save made, or gave other words, as the saved workbook `now` has it. */
export async function rulesMade(
  now: { readonly doc: OpenDocument; readonly model: WorkbookModel },
  written: readonly SheetEdit[],
  named: (sheet: string) => string,
  calculator: Calculator,
  deadlineMs: number,
): Promise<string[]> {
  const held = heldRules(written, now.model, named);
  if (held.length === 0) return [];
  const asked = held.flatMap((h) =>
    h.tests.map((test) => ({ of: h, sheet: h.sheet, to: h.rule.at, test })),
  );
  const lit = await rulesLit(calculator, now.doc, now.model, asked, deadlineMs);
  return held.flatMap((h) => {
    const mine = lit.filter((_, k) => asked[k]?.of === h);
    const does = mine.length === 0 ? drawnText(h) : litText(h, mine);
    const tail = `${readText(h)}${besideText(h)}`;
    if (does === null && tail === "") return [];
    const what = h.edit.rule.from.length === 0 ? "new" : "changed";
    const on = h.rule.at.map((a, k) => formatA1(a, k === 0 ? h.sheet.name : null)).join(" ");
    return [`the ${what} colour rule on ${on} ${does ?? "stands, and which cells it colours was not worked out"}${tail}`];
  });
}
