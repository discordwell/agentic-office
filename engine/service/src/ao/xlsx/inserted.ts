// A formula a save writes that names a column or row the same save inserts points where the model wrote it. The save
// writes cells first and inserts last, so the insert would move such a reference past the new lines, and a formula
// that reads the inserted column would read the empty one after it. A
// reference reads as laid out, and moves with the save's inserts, unless it names only cells that hold nothing as
// laid out at the letters or numbers of lines the save inserts: then it names those lines. Such a formula is written
// again after the inserts, with every other reference moved as the save moves it.
import {
  shiftFormula,
  tokenizeFormula,
  translateFormula,
  type LineChange,
  type SheetOrder,
  type Token,
} from "../../core/formula/index.ts";
import type { SheetModel, WorkbookModel } from "../../core/sml/index.ts";
import { columnLetters, parseA1, type Area, type SheetKey } from "@agentic-office/types";
import { CELLS, chunks, item, type Call, type Item } from "./calls.ts";
import { anchored, insertBefore, mapped } from "./changed.ts";
import type { SheetEdit } from "./edits.ts";

export type Ref = Extract<Token, { readonly kind: "ref" }>;
type Span = readonly [number, number];

export interface Moves {
  readonly sheet: SheetModel;
  /** Its inserts and deletes, each at the save's base. */
  readonly edits: readonly Line[];
  /** The lines the save inserts, as the save leaves the sheet. */
  readonly rows: readonly Span[];
  readonly cols: readonly Span[];
  /** Its inserts and deletes as the shifter takes them, last line first, so each holds at the save's base. */
  readonly changes: readonly LineChange[];
}

const named = (moves: ReadonlyMap<string, Moves>, name: string): Moves | undefined =>
  [...moves.values()].find((m) => m.sheet.name.toLowerCase() === name.toLowerCase());

function orderOf(model: WorkbookModel): SheetOrder {
  return {
    key: (name) =>
      model.sheets.find((s) => s.name.toLowerCase() === name.toLowerCase())?.key ?? null,
    position: (key) => {
      const k = model.sheets.findIndex((s) => s.key === key);
      return k < 0 ? null : k;
    },
  };
}

export type Line = Extract<SheetEdit, { kind: "insert" | "delete" }>;

const changeOf = (s: SheetModel, e: Line, mine: readonly Line[]): LineChange => {
  const axis = e.axis === "rows" ? "row" : "col";
  return e.kind === "insert"
    ? { sheet: s.key, axis, at: insertBefore(e, mine), delta: e.count }
    : { sheet: s.key, axis, at: e.first, delta: -(e.last - e.first + 1) };
};

/** Each sheet a save inserts lines on, with what it inserts and moves. */
export function movesOf(model: WorkbookModel, edits: readonly SheetEdit[]): Map<string, Moves> {
  const out = new Map<string, Moves>();
  for (const s of model.sheets) {
    const mine = edits.filter(
      (e): e is Line => (e.kind === "insert" || e.kind === "delete") && e.sheet === s.name,
    );
    if (!mine.some((e) => e.kind === "insert")) continue;
    const span = (axis: "rows" | "cols"): Span[] =>
      mine.flatMap((e) => {
        if (e.kind !== "insert" || e.axis !== axis) return [];
        const at = anchored(e.after, axis, mine) + 1;
        return [[at, at + e.count - 1] as const];
      });
    const changes = mine.map((e) => changeOf(s, e, mine)).toSorted((a, b) => b.at - a.at);
    out.set(s.name, { sheet: s, edits: mine, rows: span("rows"), cols: span("cols"), changes });
  }
  return out;
}

const within = (lo: number, hi: number, spans: readonly Span[]): boolean =>
  spans.some(([a, z]) => lo >= a && hi <= z);

/** Whether a sheet holds anything in the area as laid out. */
export function holds(s: SheetModel, a: Area): boolean {
  for (const row of s.cells.rowNumbers()) {
    if (row < a.top || row > a.bottom) continue;
    for (const c of s.cells.row(row))
      if (
        c.at.col >= a.left &&
        c.at.col <= a.right &&
        (c.input.kind !== "empty" || c.cached !== null)
      )
        return true;
  }
  return false;
}

/** A reference's cells, whole columns as every row. */
export function areaOf(t: Ref): Area | null {
  const g = t.target;
  if (g.kind === "cols")
    return {
      top: 1,
      bottom: 1_048_576,
      left: Math.min(g.a.n, g.b.n),
      right: Math.max(g.a.n, g.b.n),
    };
  if (g.kind !== "cell" && g.kind !== "area") return null;
  const b = g.kind === "area" ? g.b : g.a;
  return {
    top: Math.min(g.a.row.n, b.row.n),
    bottom: Math.max(g.a.row.n, b.row.n),
    left: Math.min(g.a.col.n, b.col.n),
    right: Math.max(g.a.col.n, b.col.n),
  };
}

/** Whether a reference names only lines the save inserts, at cells that hold nothing as laid out. */
function namesInserted(t: Ref, host: string, moves: ReadonlyMap<string, Moves>): boolean {
  const p = t.prefix;
  if (p !== null && (p.book !== null || p.last !== null)) return false;
  const m = named(moves, p?.first ?? host);
  const a = areaOf(t);
  if (m === undefined || a === null) return false;
  const rows = t.target.kind !== "cols" && within(a.top, a.bottom, m.rows);
  return (within(a.left, a.right, m.cols) || rows) && !holds(m.sheet, a);
}

/** A reference the shifter leaves alone, and the text it is written as; a list of them is in the formula's order. */
export type Kept = readonly [Ref, string];

/** The formula as the save leaves its sheets: each kept reference as its text says, every other reference moved. */
export function asLeft(
  formula: string,
  host: SheetKey,
  keep: readonly Kept[],
  model: WorkbookModel,
  moves: ReadonlyMap<string, Moves>,
): string | null {
  // Each kept reference stands in as a name while the rest move: the shifter never moves a name.
  let text = formula;
  for (let k = keep.length - 1; k >= 0; k--) {
    const t = keep[k]?.[0];
    if (t !== undefined) text = `${text.slice(0, t.start)}KEEP_REF_${k}_${text.slice(t.end)}`;
  }
  const site = { host, sheets: orderOf(model) };
  for (const m of moves.values())
    for (const change of m.changes) {
      const s = shiftFormula(text, site, change);
      if (!s.ok || s.broken.length > 0) return null;
      text = s.text;
    }
  return text.replace(/KEEP_REF_(\d+)_/gu, (_, n: string) => keep[Number(n)]?.[1] ?? "");
}

/** A base address on `sheet` as the save leaves it; null when the save deletes it. */
function moved(at: string, sheet: string, moves: ReadonlyMap<string, Moves>): Area | null {
  const p = parseA1(at);
  if (!p.ok) return null;
  const m = moves.get(sheet);
  if (m === undefined) return p.range;
  const r = p.range;
  const [top, bottom] = [mapped(r.top, "rows", m.edits), mapped(r.bottom, "rows", m.edits)];
  const [left, right] = [mapped(r.left, "cols", m.edits), mapped(r.right, "cols", m.edits)];
  return top === null || bottom === null || left === null || right === null
    ? null
    : { top, bottom, left, right };
}

const formulaOf = (e: SheetEdit): string | null =>
  e.kind === "fill"
    ? e.formula
    : e.kind === "set" && typeof e.value === "string" && e.value.startsWith("=")
      ? e.value
      : null;

/**
 * Each cell of `area` set to `text` as it reads from that cell, expecting `was`, the formula the inserts left there:
 * a set over a cell that holds something names what it holds.
 */
function cellItems(e: SheetEdit, area: Area, text: string, was: string): Item[] {
  const out: Item[] = [];
  const from = { row: area.top, col: area.left };
  for (let row = area.top; row <= area.bottom; row++)
    for (let col = area.left; col <= area.right; col++) {
      const [f, w] = [
        translateFormula(text, from, { row, col }),
        translateFormula(was, from, { row, col }),
      ];
      out.push(
        item(e, "cells", {
          at: `${columnLetters(col)}${row}`,
          value: `=${f?.text ?? text}`,
          expect: `=${w?.text ?? was}`,
        }),
      );
    }
  return out;
}

export interface Again {
  /** The calls that write the formulas again, at the draft after the inserts. */
  readonly calls: readonly Call[];
  /** The receipt's line for each formula written again. */
  readonly said: readonly string[];
}

/** The formulas a save wrote that name lines it inserts, written again as the save leaves its sheets. */
export function writtenAgain(model: WorkbookModel, edits: readonly SheetEdit[]): Again {
  const moves = movesOf(model, edits);
  const bySheet = new Map<string, Item[]>();
  const said: string[] = [];
  for (const e of moves.size === 0 ? [] : edits) {
    const formula = formulaOf(e);
    const host = model.sheets.find((s) => "sheet" in e && s.name === e.sheet);
    const t = formula === null ? null : tokenizeFormula(formula.slice(1));
    if (
      formula === null ||
      host === undefined ||
      t?.ok !== true ||
      (e.kind !== "set" && e.kind !== "fill")
    )
      continue;
    const src = t.tokens.text;
    const keep = t.tokens.list.flatMap((k): Kept[] =>
      k.kind === "ref" && namesInserted(k, host.name, moves) ? [[k, src.slice(k.start, k.end)]] : [],
    );
    const text = keep.length === 0 ? null : asLeft(src, host.key, keep, model, moves);
    const was = text === null ? null : asLeft(src, host.key, [], model, moves);
    const area = moved(e.kind === "fill" ? e.range : e.at, e.sheet, moves);
    if (text === null || was === null || area === null) continue;
    const items = bySheet.get(e.sheet);
    if (items === undefined) bySheet.set(e.sheet, cellItems(e, area, text, was));
    else items.push(...cellItems(e, area, text, was));
    const refs = keep.map(([, text]) => text).join(", ");
    const cells = (area.bottom - area.top + 1) * (area.right - area.left + 1);
    said.push(
      `${e.sheet}!${columnLetters(area.left)}${area.top}${cells > 1 ? ` and ${cells - 1} more` : ""}: ${refs} in the formula names the lines this save inserted, as written`,
    );
  }
  return {
    calls: [...bySheet].flatMap(([sheet, items]) => chunks("sheet.set", sheet, items, CELLS)),
    said,
  };
}
