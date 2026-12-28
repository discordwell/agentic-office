// The workbook's turn-end checks: package from the parts; scope, references and values from the base and the draft
// through the coordinate history; round trip from the draft saved and read again. Each statement is of the closed
// catalogue. A new error that is listed does not fail by itself: hiding it is what the claims fail.
import type {
  CheckResult,
  DocSessionDeps,
  DraftCoordinates,
  SheetStatement,
} from "@agentic-office/contracts";
import { CALC_DEADLINES, calcDeadlineOf, printWorthSaying } from "@agentic-office/contracts";
import { checkNames } from "@agentic-office/contracts/results";
import type { CellAt, DraftRev } from "@agentic-office/types";
import { addressOf, cellOfKey, keyOf, sameValue, workedOut } from "../../core/calc/index.ts";
import { asCellValue } from "../../core/calc/cells.ts";
import { sheetPackageStatements } from "../../core/checks/sheet-package.ts";
import { tableContrast } from "../../core/checks/sheet-look.ts";
import { printPagesOf } from "../../core/printing/index.ts";
import { shownFormula } from "../../core/formula/index.ts";
import { later } from "../../core/later.ts";
import { reopenPackage } from "../../core/opc/index.ts";
import { mapForward, mapRangeForward } from "../../core/refs/map.ts";
import { shownAt } from "../../core/sheet-ops/context.ts";
import { readWorkbook, rowsApart, type CellModel, type SheetModel, type WorkbookModel } from "../../core/sml/index.ts";
import { movedSince } from "./forward.ts";
import { coordinatesOf } from "./names.ts";
import { inBase } from "./turn.ts";
import type { SheetView } from "./types.ts";

export const SHEET_COVERS: {
  readonly checked: readonly string[];
  readonly notChecked: readonly string[];
} = {
  checked: checkNames([
    "package",
    "scope",
    "references",
    "values",
    "layout",
    "round_trip",
    "claims",
  ]),
  notChecked: [
    "whether Excel opens the file without repair",
    "how charts look",
    "tracked changes (a workbook has none)",
  ],
};

const result = (
  check: CheckResult["check"],
  statements: readonly SheetStatement[],
  soft = false,
): CheckResult => ({
  check,
  state: statements.length === 0 || soft ? "pass" : "fail",
  statements,
});
const cellAt = (m: WorkbookModel, at: CellAt): CellModel | undefined =>
  m.sheets.find((s) => s.key === at.sheet)?.cells.get(at.row, at.col);
const sameCell = (a: CellModel | undefined, b: CellModel | undefined): boolean =>
  JSON.stringify(a?.input ?? { kind: "empty" }) === JSON.stringify(b?.input ?? { kind: "empty" }) &&
  (a?.xf ?? 0) === (b?.xf ?? 0);

/** A base formula as the turn's line shifts and sheet renames leave it, which a cell nobody wrote must hold. */
function shiftedInput(c: CellModel, view: SheetView): CellModel["input"] {
  const f = c.formula;
  if (f === null || f.storage === "data_table" || !f.parsed) return c.input;
  const moved = movedSince(view, c.at.sheet, f.stored, 0 as DraftRev);
  return { kind: "formula", text: `=${shownFormula(moved.text)}` };
}

/**
 * The rows of a sheet of the one book that the other may hold otherwise, by the pieces they share; all of them where the
 * turn moved lines or sheets, since a cell that then stands as it stood may be wrong.
 */
function rowsToCheck(view: SheetView, s: SheetModel, other: WorkbookModel): readonly number[] {
  const moved = coordinatesOf(view).some((c) => c.shifts.length + c.renames.length + c.added.length + c.removed.length > 0);
  const o = moved ? undefined : other.sheets.find((x) => x.key === s.key);
  return o === undefined ? s.cells.rowNumbers() : rowsApart(s.cells, o.cells).was;
}

/** Every base cell, mapped forward, against the draft: a change no receipt declared is scope.unreceipted_cell. */
function scope(view: SheetView): SheetStatement[] {
  const base = view.base.model;
  const draft = view.state.model;
  const history = coordinatesOf(view);
  const out: SheetStatement[] = [];
  const seen = new Set<string>();
  const { declared, widened } = view.state.turn;
  for (const s of base.sheets)
    for (const r of rowsToCheck(view, s, draft))
      for (const c of s.cells.row(r)) {
        const m = mapForward(c.at, 0 as DraftRev, view.draft, history);
        if (!m.ok) continue;
        const key = keyOf(m.at);
        seen.add(key);
        const now = cellAt(draft, m.at);
        const want = { ...c, input: shiftedInput(c, view) };
        if (sameCell(want, now) || declared.has(key) || widened.has(key)) continue;
        const sheet = draft.sheets.find((x) => x.key === m.at.sheet);
        if (sheet === undefined) continue;
        out.push({
          kind: "scope.unreceipted_cell",
          at: addressOf(draft, m.at),
          before: shownAt(base, s, c.at),
          after: shownAt(draft, sheet, m.at),
        });
      }
  for (const s of draft.sheets)
    for (const r of rowsToCheck(view, s, base))
      for (const c of s.cells.row(r)) {
        const k = keyOf(c.at);
        if (seen.has(k) || view.state.turn.declared.has(k) || c.input.kind === "empty") continue;
        if (view.base.model.sheets.every((x) => x.key !== s.key)) continue;
        out.push({
          kind: "scope.unreceipted_cell",
          at: addressOf(draft, c.at),
          before: { ...shownAt(draft, s, c.at), shown: "", raw: "", formula: null },
          after: shownAt(draft, s, c.at),
        });
      }
  return out;
}

/** An independent pass: each base formula the turn did not write still reads, in the draft, what its references read. */
function references(view: SheetView): SheetStatement[] {
  const base = view.base.model;
  const draft = view.state.model;
  const history = coordinatesOf(view);
  const out: SheetStatement[] = [];
  for (const s of base.sheets)
    for (const r of rowsToCheck(view, s, draft))
      for (const c of s.cells.row(r)) {
        if (c.formula === null) continue;
        const m = mapForward(c.at, 0 as DraftRev, view.draft, history);
        if (!m.ok) continue;
        const key = keyOf(m.at);
        if (view.state.turn.declared.has(key) || view.state.turn.widened.has(key)) continue;
        const now = cellAt(draft, m.at);
        const f = now?.formula ?? null;
        if (f === null) continue;
        if (!c.formula.parsed) {
          if (f.stored !== c.formula.stored)
            out.push({
              kind: "references.unparsed_written",
              at: addressOf(draft, m.at),
              formula: f.stored,
            });
          continue;
        }
        out.push(
          ...movedWrong(view, history, { at: c.at, formula: c.formula }, { at: m.at, formula: f }),
        );
      }
  return [...out, ...unknownTargets(view)];
}

type Formula = NonNullable<CellModel["formula"]>;
const pointers = (f: Formula) =>
  f.refs.flatMap((x) => (x.kind === "cell" || x.kind === "range" ? [x] : []));

/** Each cell or range reference of a base formula the draft holds pointing elsewhere than the history moves it. */
function movedWrong(
  view: SheetView,
  history: readonly DraftCoordinates[],
  c: { readonly at: CellAt; readonly formula: Formula },
  now: { readonly at: CellAt; readonly formula: Formula },
): SheetStatement[] {
  const draft = view.state.model;
  const was = pointers(c.formula);
  const is = pointers(now.formula);
  if (was.length !== is.length) return [];
  return was.flatMap((ref, i): SheetStatement[] => {
    const g = is[i]?.range;
    const sheet = ref.sheet ?? c.at.sheet;
    const want = mapRangeForward({ sheet, ...ref.range }, 0 as DraftRev, view.draft, history);
    if (g === undefined || !want.ok) return [];
    const w = want.range;
    if (w.top === g.top && w.left === g.left && w.bottom === g.bottom && w.right === g.right)
      return [];
    return [
      {
        kind: "references.moved_wrong",
        at: addressOf(draft, now.at),
        formula: now.formula.stored,
        expected: addressOf(draft, { sheet, row: w.top, col: w.left }),
      },
    ];
  });
}

/** A defined name a formula the turn wrote calls, which the workbook does not define. */
function unknownTargets(view: SheetView): SheetStatement[] {
  const draft = view.state.model;
  const names = new Set(draft.names.map((n) => n.name.toLowerCase()));
  const out: SheetStatement[] = [];
  const tab = new Map(draft.sheets.map((s, k) => [s.key, k]));
  const written = [...view.state.turn.declared.keys()].flatMap((k) => cellOfKey(k) ?? []);
  for (const at of written.sort((a, b) => (tab.get(a.sheet) ?? 0) - (tab.get(b.sheet) ?? 0) || a.row - b.row || a.col - b.col))
    for (const ref of cellAt(draft, at)?.formula?.refs ?? [])
      if (ref.kind === "name" && !names.has(ref.name.toLowerCase()))
        out.push({ kind: "references.unknown_target", at: addressOf(draft, at), reference: ref.name });
  return out;
}

const errorIn = (c: CellModel | undefined): string | null =>
  c?.formula !== null && c?.cached?.kind === "error" ? c.cached.e : null;

/** The draft held against what it was worked out to: every affected formula cell's stored value is the engine's, and new errors. */
async function values(view: SheetView, deps: DocSessionDeps): Promise<SheetStatement[]> {
  const draft = view.state.model;
  const base = view.base.model;
  const out: SheetStatement[] = [];
  const affected = [...view.state.turn.affected, ...view.state.turn.declared.keys()];
  if (affected.length === 0) return out;
  const cells = [...new Set(affected)].flatMap((key) => cellOfKey(key) ?? []);
  const deadline = calcDeadlineOf(deps.policy, CALC_DEADLINES.batchMs);
  const { outcome } = await workedOut(deps.calculator, view.state.doc, draft, cells, deadline);
  const circular = new Set(outcome.ok ? outcome.circular : []);
  for (const key of new Set(affected)) {
    const at = cellOfKey(key);
    const c = at === null ? undefined : cellAt(draft, at);
    if (at === null || c === undefined || c.formula === null) continue;
    const address = addressOf(draft, at);
    if (c.cached === null && !draft.calc.fullCalcOnLoad)
      out.push({ kind: "values.not_computed_without_flag", at: address });
    if (circular.has(key))
      out.push({ kind: "values.circular_introduced", at: address, cycle: [address] });
    const engine =
      outcome.ok && !outcome.unsupported.has(key) ? outcome.values.get(key) : undefined;
    const v = engine === undefined ? undefined : asCellValue(engine);
    if (c.cached !== null && v !== undefined && !sameValue(c.cached, v))
      out.push({
        kind: "values.stale_cached",
        at: address,
        stored: JSON.stringify(c.cached),
        engine: JSON.stringify(v),
      });
    const was = inBase(view, at);
    out.push(...errorStatements(address, c, was === null ? undefined : cellAt(base, was)));
  }
  return out;
}

/** A new error in a formula cell: #REF! and #NAME? by name, any other as values.new_error. */
function errorStatements(
  address: string,
  c: CellModel,
  old: CellModel | undefined,
): SheetStatement[] {
  const e = errorIn(c);
  const formula = c.formula?.stored ?? "";
  if (e === null || errorIn(old) === e) return [];
  if (e === "#REF!") return [{ kind: "values.ref_error_introduced", at: address, formula }];
  if (e === "#NAME?") return [{ kind: "values.name_error_introduced", at: address, formula }];
  return [{ kind: "values.new_error", at: address, error: e as never }];
}

/** The draft saved and read again shows every cell as the draft does; what is read of a part that holds the same bytes is the same. */
function roundTrip(view: SheetView, deps: DocSessionDeps): SheetStatement[] {
  const opened = reopenPackage(view.state.doc, deps.limits);
  if (opened.ok && opened.doc === view.state.doc) return [];
  const read = opened.ok ? readWorkbook(opened.doc) : null;
  if (read === null || !read.ok) return [];
  const draft = view.state.model;
  const codes = (m: WorkbookModel): string => JSON.stringify([m.date1904, m.styles.xfs.map((x) => x.code)]);
  const alike = codes(draft) === codes(read.model);
  const out: SheetStatement[] = [];
  for (const s of draft.sheets) {
    const back = read.model.sheets.find((x) => x.key === s.key);
    if (back === undefined) continue;
    for (const r of alike ? rowsApart(s.cells, back.cells).was : s.cells.rowNumbers())
      for (const c of s.cells.row(r)) {
        const a = shownAt(draft, s, c.at);
        const b = shownAt(read.model, back, c.at);
        if (a.shown !== b.shown || a.formula !== b.formula)
          out.push({
            kind: "round_trip.cell_differs",
            at: addressOf(draft, c.at),
            before: a,
            after: b,
          });
      }
  }
  return out;
}

/** How each sheet the turn wrote or made prints in Excel, where a reader would want to know. */
function printing(view: SheetView): SheetStatement[] {
  const model = view.state.model;
  const written = new Set([...view.state.turn.declared.keys()].map((k) => cellOfKey(k)?.sheet));
  return model.sheets.flatMap((sheet): SheetStatement[] => {
    const made = view.base.model.sheets.every((b) => b.key !== sheet.key);
    if (sheet.kind !== "worksheet" || (!made && !written.has(sheet.key))) return [];
    const pages = printPagesOf(model, sheet);
    return printWorthSaying(pages) ? [{ kind: "layout.print", pages }] : [];
  });
}

/**
 * How Excel draws the draft's tables and prints its sheets. Only a table the turn made or a cell it wrote that Excel
 * draws unreadable fails; print facts are listed.
 */
function layout(view: SheetView): CheckResult {
  const base = new Set(
    view.base.model.sheets.flatMap((s) => s.tables.map((t) => t.name.toLowerCase())),
  );
  const declared = view.state.turn.declared;
  const contrast = tableContrast(
    view.state.model,
    (_sheet, t, cells) =>
      !base.has(t.name.toLowerCase()) || cells.some((c) => declared.has(keyOf(c))),
  );
  // How a sheet prints fails nothing: it is worked out for whoever reads the statements.
  const statements = later(() => [...contrast, ...printing(view)]);
  return {
    check: "layout",
    state: contrast.some((s) => s.kind === "layout.table_contrast" && s.turn) ? "fail" : "pass",
    get statements() {
      return statements();
    },
  };
}

export async function sheetChecks(view: SheetView, deps: DocSessionDeps): Promise<CheckResult[]> {
  const v = await values(view, deps);
  return [
    result("package", sheetPackageStatements(view.state.doc, view.state.model)),
    result("scope", scope(view)),
    result("references", references(view)),
    result(
      "values",
      v,
      v.every((s) => s.kind === "values.new_error"),
    ),
    layout(view),
    result("round_trip", roundTrip(view, deps)),
  ];
}
