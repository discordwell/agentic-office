// The workbook's effect guard. The write path saves the draft, reopens the bytes with the same reader, and calls
// this. Every cell the batch declared holds its declared input and xf; every other cell of the draft before, mapped
// through the batch's shifts and renames, holds the same input and xf; every value that changed is in a cell the
// recalculation lists; every value written is the engine's; every width and pane the batch declared holds, and no
// other changed; and every part outside the effect's list keeps its bytes. Any difference refuses the batch with
// core_fault.
import type {
  CellInput,
  CellValue,
  OpenDocument,
  SheetEffect,
  SheetEffectDiff,
} from "@agentic-office/contracts";
import { parseA1, type CellAt, type SheetKey } from "@agentic-office/types";
import { addressOf, keyOf, sameValue } from "../calc/index.ts";
import { renameSheet, shiftFormula, shownFormula, type SheetOrder } from "../formula/index.ts";
import { packagePart, packageParts, partBytes } from "../opc/index.ts";
import { panesAfter } from "../refs/panes.ts";
import type { CellModel, SheetModel, WorkbookModel } from "../sml/index.ts";
import { noteDiffs, printDiffs } from "./verify-notes.ts";

export interface SheetState {
  readonly doc: OpenDocument;
  readonly model: WorkbookModel;
}

/** Each recalculated cell, by "sheetKey!A1", and the value the engine gave it; null where it left no value. */
export type EngineWrites = ReadonlyMap<string, CellValue | null>;

const LISTED = 20;

function sameInput(a: CellInput, b: CellInput): boolean {
  if (a.kind !== b.kind) return false;
  switch (a.kind) {
    case "empty":
      return true;
    case "number":
      return a.n === (b as { n: number }).n;
    case "text":
      return a.s === (b as { s: string }).s;
    case "bool":
      return a.b === (b as { b: boolean }).b;
    case "error":
      return a.e === (b as { e: string }).e;
    case "formula":
      return a.text === (b as { text: string }).text;
  }
}

const EMPTY: CellInput = { kind: "empty" };
const show = (i: CellInput): string => JSON.stringify(i);

function orderOf(model: WorkbookModel): SheetOrder {
  const keys = new Map(model.sheets.map((s) => [s.name.toLowerCase(), s.key] as const));
  return {
    key: (name) => keys.get(name.toLowerCase()) ?? null,
    position: (key) => {
      const at = model.sheets.findIndex((s) => s.key === key);
      return at < 0 ? null : at;
    },
  };
}

/** Where a cell of the draft before lands after the batch's shifts, or null when a delete took it. */
function mapped(at: CellAt, effect: SheetEffect): CellAt | null {
  let { row, col } = at;
  for (const s of effect.coordinates.shifts) {
    if (s.sheet !== at.sheet) continue;
    const line = s.axis === "row" ? row : col;
    if (line < s.at) continue;
    if (s.delta < 0 && line < s.at - s.delta) return null;
    if (s.axis === "row") row += s.delta;
    else col += s.delta;
  }
  return { sheet: at.sheet, row, col };
}

/** The input a formula cell of the draft before must hold after the batch's shifts and renames. */
function expectedInput(c: CellModel, before: WorkbookModel, effect: SheetEffect): CellInput {
  const f = c.formula;
  const shifts = effect.coordinates.shifts;
  const renames = effect.coordinates.renames;
  if (f === null || f.storage === "data_table" || (shifts.length === 0 && renames.length === 0))
    return c.input;
  let stored = f.stored;
  const site = { host: c.at.sheet, sheets: orderOf(before) };
  for (const s of shifts) {
    const r = shiftFormula(stored, site, s);
    if (r.ok) stored = r.text;
  }
  for (const r of renames) stored = renameSheet(stored, r.from, r.to)?.text ?? stored;
  return { kind: "formula", text: `=${shownFormula(stored)}` };
}

const cellIn = (model: WorkbookModel, at: CellAt): CellModel | undefined =>
  model.sheets.find((s) => s.key === at.sheet)?.cells.get(at.row, at.col);

function partDiffs(
  before: OpenDocument,
  after: OpenDocument,
  effect: SheetEffect,
): SheetEffectDiff[] {
  const declared = new Set(effect.parts.map((p) => p.toLowerCase()));
  const out: SheetEffectDiff[] = [];
  const names = new Set([...packageParts(before), ...packageParts(after)].map((p) => p.name));
  for (const name of names) {
    if (declared.has(name.toLowerCase())) continue;
    if (packagePart(before, name) === packagePart(after, name)) continue;
    const a = partBytes(before, name);
    const b = partBytes(after, name);
    const same =
      a?.ok === true &&
      b?.ok === true &&
      a.bytes.length === b.bytes.length &&
      a.bytes.every((x, i) => x === b.bytes[i]);
    if (!same)
      out.push({
        at: null,
        what: "part_outside_effect",
        detail: `${name} changed outside the effect's parts`,
      });
  }
  return out;
}

function declaredDiffs(after: WorkbookModel, effect: SheetEffect): SheetEffectDiff[] {
  const out: SheetEffectDiff[] = [];
  for (const d of effect.cells) {
    const c = cellIn(after, d.at);
    const input = c?.input ?? EMPTY;
    const xf = c?.xf ?? 0;
    if (sameInput(input, d.input) && xf === d.xf) continue;
    const detail = `declared ${show(d.input)} xf ${d.xf}, found ${show(input)} xf ${xf}`;
    out.push({ at: addressOf(after, d.at), what: "declared_cell_differs", detail });
  }
  return out;
}

/** One undeclared cell of the draft before, at its mapped address: the same input and xf, and its own value unless
 * recalculation lists it. */
function keptCell(
  c: CellModel,
  at: CellAt,
  before: WorkbookModel,
  after: WorkbookModel,
  effect: SheetEffect,
  recalculated: boolean,
): SheetEffectDiff | null {
  const now = cellIn(after, at);
  const want = expectedInput(c, before, effect);
  const input = now?.input ?? EMPTY;
  const xf = now?.xf ?? 0;
  if (!sameInput(input, want) || xf !== c.xf) {
    const detail = `held ${show(want)} xf ${c.xf}, found ${show(input)} xf ${xf}`;
    return { at: addressOf(after, at), what: "untouched_cell_differs", detail };
  }
  if (recalculated || sameCached(c.cached, now?.cached ?? null)) return null;
  const detail = "its stored value changed, and no recalculation lists it";
  return { at: addressOf(after, at), what: "value_unexplained", detail };
}

/** The cells of the draft before, at their mapped addresses, and every cell that appeared undeclared. */
function untouchedDiffs(
  before: WorkbookModel,
  after: WorkbookModel,
  effect: SheetEffect,
): SheetEffectDiff[] {
  const out: SheetEffectDiff[] = [];
  const declared = new Set(effect.cells.map((c) => keyOf(c.at)));
  const recalculated = new Set(effect.recalculated.map(keyOf));
  const removed = new Set<SheetKey>(effect.coordinates.removed.map((r) => r.sheet));
  const seen = new Set<string>();
  // A row that no write reached is the same row in both, and the two hold the same cells there.
  const still = effect.coordinates.shifts.length + effect.coordinates.renames.length === 0;
  const rowsOf = (model: WorkbookModel, other: WorkbookModel): CellModel[] =>
    model.sheets.flatMap((s) => {
      const was = still ? other.sheets.find((x) => x.key === s.key)?.cells : undefined;
      return s.cells.rowNumbers().flatMap((r) => (was !== undefined && was.row(r) === s.cells.row(r) ? [] : s.cells.row(r)));
    });
  for (const c of rowsOf(before, after)) {
    const at = removed.has(c.at.sheet) ? null : mapped(c.at, effect);
    if (at === null) continue;
    const key = keyOf(at);
    seen.add(key);
    if (declared.has(key)) continue;
    const d = keptCell(c, at, before, after, effect, recalculated.has(key));
    if (d !== null) out.push(d);
  }
  for (const c of rowsOf(after, before)) {
    const key = keyOf(c.at);
    const blank = c.input.kind === "empty" && c.cached === null && c.xf === 0;
    // One that a formula's answer lies over now, whose value is held to the engine's below.
    const laid = c.role === "spill_member" && c.input.kind === "empty" && recalculated.has(key);
    if (seen.has(key) || declared.has(key) || blank || laid) continue;
    out.push({
      at: addressOf(after, c.at),
      what: "untouched_cell_differs",
      detail: "a cell the batch did not declare appeared",
    });
  }
  return out;
}

function engineDiffs(
  after: WorkbookModel,
  effect: SheetEffect,
  engine: EngineWrites,
): SheetEffectDiff[] {
  const out: SheetEffectDiff[] = [];
  for (const at of effect.recalculated) {
    const want = engine.get(keyOf(at));
    const now = cellIn(after, at)?.cached ?? null;
    const ok = want === undefined ? false : want === null ? now === null : sameValue(want, now);
    if (ok) continue;
    const gave = want === undefined ? "nothing recorded" : JSON.stringify(want);
    out.push({
      at: addressOf(after, at),
      what: "value_not_engine",
      detail: `the engine gave ${gave}, the file holds ${JSON.stringify(now)}`,
    });
  }
  return out;
}

const panes = (f: SheetModel["frozen"]): string =>
  f === null || (f.rows === 0 && f.cols === 0) ? "none" : `${f.rows} rows, ${f.cols} columns`;
const widthAt = (s: SheetModel, col: number): number => s.cols.get(col)?.size ?? s.defaultWidth;

/** Each row height the batch declared, as declared. */
function heightDiffs(
  s: SheetModel,
  said:
    | { readonly heights?: readonly { readonly row: number; readonly height: number }[] }
    | undefined,
): SheetEffectDiff[] {
  return (said?.heights ?? []).flatMap((h) => {
    const size = s.rows.get(h.row)?.size;
    return size === h.height
      ? []
      : [
          {
            at: s.name,
            what: "layout_differs" as const,
            detail: `row ${h.row} is ${size ?? "the default"} high, not ${h.height}`,
          },
        ];
  });
}

type LayoutEffect = NonNullable<SheetEffect["layout"]>[number];

/** Each row and column the batch hid or showed again, as declared. */
function hiddenDiffs(s: SheetModel, said: LayoutEffect | undefined): SheetEffectDiff[] {
  return (said?.hidden ?? []).flatMap((h) => {
    const is = (h.axis === "rows" ? s.rows : s.cols).get(h.line)?.hidden ?? false;
    const what = `${h.axis === "rows" ? "row" : "column"} ${h.line} is ${is ? "" : "not "}hidden`;
    return is === h.hidden ? [] : [{ at: s.name, what: "layout_differs" as const, detail: what }];
  });
}

/** Each declared width, height and pane as declared; every other column's width and every other sheet's panes as
 * before. */
function layoutDiffs(
  before: WorkbookModel,
  after: WorkbookModel,
  effect: SheetEffect,
): SheetEffectDiff[] {
  const out: SheetEffectDiff[] = [];
  for (const s of after.sheets) {
    const was = before.sheets.find((b) => b.key === s.key);
    const said = effect.layout?.find((l) => l.sheet === s.key);
    out.push(...printDiffs(s, was, said, effect));
    const stood = was?.frozen ?? null;
    const want = said?.frozen === undefined ? panesAfter(stood, effect.coordinates.shifts.filter((x) => x.sheet === s.key)) : said.frozen;
    // A view that starts further down keeps its panes as they stood.
    if (panes(want) !== panes(s.frozen) && (said?.frozen !== undefined || panes(stood) !== panes(s.frozen)))
      out.push({
        at: s.name,
        what: "layout_differs",
        detail: `panes ${panes(s.frozen)}, not ${panes(want)}`,
      });
    const widths = new Map((said?.widths ?? []).map((w) => [w.col, w.width]));
    for (const [col, width] of widths)
      if (Math.abs(widthAt(s, col) - width) > 1e-6)
        out.push({
          at: s.name,
          what: "layout_differs",
          detail: `column ${col} is ${widthAt(s, col)}, not ${width}`,
        });
    out.push(...heightDiffs(s, said), ...hiddenDiffs(s, said));
    if (was === undefined) continue;
    // With no column moved, a column that gained an entry is seen too; else each old one at its new place.
    const moved = effect.coordinates.shifts.some((x) => x.sheet === s.key && x.axis === "col");
    const cols = moved
      ? [...was.cols.keys()]
      : [...new Set([...was.cols.keys(), ...s.cols.keys()])];
    for (const col of cols) {
      const to = mapped({ sheet: s.key, row: 1, col }, effect)?.col;
      if (to === undefined || widths.has(to) || widthAt(was, col) === widthAt(s, to)) continue;
      out.push({
        at: s.name,
        what: "layout_differs",
        detail: `column ${to}'s width changed undeclared`,
      });
    }
  }
  return out;
}

const chartKey = (c: { kind: unknown; title: unknown; series: unknown }): string =>
  JSON.stringify([c.kind, c.title, c.series]);
// A line or tab op rewrites an undeclared chart's references (core/refs); partDiffs holds a chart part it did not write.
const shapeKey = (c: { kind: unknown; title: string | null; series: readonly unknown[] }): string =>
  JSON.stringify([c.kind, isLinked(c.title) ? "a cell's" : c.title, c.series.length]);
/** A title that a cell gives, which is held as the cell's reference. */
const isLinked = (title: string | null): boolean => title?.includes("!") === true && parseA1(title).ok;

/** Each declared chart as declared, a deleted one gone; every other chart still there with its kind, title and number of series. */
function chartDiffs(
  before: WorkbookModel,
  after: WorkbookModel,
  effect: SheetEffect,
): SheetEffectDiff[] {
  const out: SheetEffectDiff[] = [];
  const said = new Map((effect.charts ?? []).map((c) => [c.part.toLowerCase(), c]));
  for (const s of after.sheets) {
    const was = before.sheets.find((b) => b.key === s.key)?.charts ?? [];
    const now = new Map(s.charts.map((c) => [c.part.toLowerCase(), c]));
    for (const [part, d] of said) {
      if (d.sheet !== s.key) continue;
      const got = now.get(part);
      if (d.deleted ? got !== undefined : got === undefined || chartKey(got) !== chartKey(d))
        out.push({
          at: s.name,
          what: "chart_differs",
          detail: `${part}: declared ${d.deleted ? "deleted" : chartKey(d)}, found ${got === undefined ? "none" : chartKey(got)}`,
        });
    }
    for (const c of was) {
      const got = now.get(c.part.toLowerCase());
      if (said.has(c.part.toLowerCase())) continue;
      if (got === undefined || shapeKey(got) !== shapeKey(c))
        out.push({ at: s.name, what: "chart_differs", detail: `${c.part} changed undeclared` });
    }
  }
  return out;
}

/** Each table the batch declared, on its sheet under its name over its range. */
function tableDiffs(after: WorkbookModel, effect: SheetEffect): SheetEffectDiff[] {
  return (effect.tables ?? []).flatMap((d): SheetEffectDiff[] => {
    const s = after.sheets.find((x) => x.key === d.sheet);
    const t = s?.tables.find((x) => x.part.toLowerCase() === d.part.toLowerCase());
    const same =
      t !== undefined &&
      t.name === d.name &&
      JSON.stringify([t.range.top, t.range.left, t.range.bottom, t.range.right]) ===
        JSON.stringify([d.range.top, d.range.left, d.range.bottom, d.range.right]);
    return same
      ? []
      : [
          {
            at: s?.name ?? null,
            what: "table_differs",
            detail: `${d.part} is not the table "${d.name}" declared`,
          },
        ];
  });
}

/**
 * Every difference between what the batch declared and what the reopened draft holds, at most 20; empty when none.
 * `engine` is what the batch's recalculation wrote, as applySheetOps returns it.
 */
export function verifySheetEffect(
  before: SheetState,
  reopened: SheetState,
  effect: SheetEffect,
  engine: EngineWrites,
): SheetEffectDiff[] {
  return [
    ...declaredDiffs(reopened.model, effect),
    ...untouchedDiffs(before.model, reopened.model, effect),
    ...engineDiffs(reopened.model, effect, engine),
    ...layoutDiffs(before.model, reopened.model, effect),
    ...chartDiffs(before.model, reopened.model, effect),
    ...tableDiffs(reopened.model, effect),
    ...noteDiffs(before.model, reopened.model, effect),
    ...partDiffs(before.doc, reopened.doc, effect),
  ].slice(0, LISTED);
}

function sameCached(a: CellValue | null, b: CellValue | null): boolean {
  if (a === null || b === null) return a === b;
  return sameValue(a, b) && sameValue(b, a);
}
