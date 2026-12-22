// A workbook as it is now against the workbook as it was: what is gone from it, what reads or shows something else than
// a person would expect, and, with none to go by, what is wrong in itself.
import { sheetStatementText } from "@agentic-office/contracts";
import { parseA1, type Area } from "@agentic-office/types";
import type { CellModel, SheetModel, WorkbookModel } from "../../core/sml/index.ts";
import { sheetPackageStatements } from "../../core/checks/sheet-package.ts";
import { repairedLists } from "../../core/opc/index.ts";
import { mends } from "../../core/sheet-write/mend.ts";
import type { SheetEdit } from "../xlsx/edits.ts";
import { blankFindings } from "./book-blanks.ts";
import { editsOf } from "./book-edits.ts";
import { colsNow, rowsNow, type RowMap } from "./book-rows.ts";
import { bookStops } from "./book-stops.ts";
import { settingsLeft } from "./book-settings.ts";
import { shiftedIn, stuckFormulas, type Sheets } from "./book-shifted.ts";
import { rebuiltFindings } from "./book-rebuilt.ts";
import { bookHolding, sheetsNow, type BookRead } from "./book-things.ts";
import { cellFindings, staleFindings, valueless, type Worked } from "./book-values.ts";
import { faintFindings } from "./book-faint.ts";
import { chartFindings } from "./charts-drawn.ts";
import { mendOf, misreadParts } from "./misread.ts";
import { openFindings, packageFaults } from "./opens.ts";
import { goneFrom, goneSaid, type Finding, type Thing } from "./things.ts";

/** The sheets of the old workbook that are none of the new one's, each one line for all it held. */
function sheetsGone(was: WorkbookModel, still: ReadonlyMap<SheetModel, SheetModel>): Thing[] {
  return was.sheets
    .filter((s) => !still.has(s) && s.used !== null)
    .map((s): Thing => ({ kind: "sheet", home: "the workbook", same: s.name, words: s.name, place: "", beside: [] }));
}

function gone(was: BookRead, now: BookRead, still: ReadonlyMap<SheetModel, SheetModel>, joined: boolean): Finding[] {
  const oldName = new Map([...still].map(([a, b]) => [b, a.name] as const));
  const homes = new Set([...still.keys()].map((s) => `sheet "${s.name}"`));
  const lost = goneFrom(bookHolding(was), bookHolding(now, (s) => oldName.get(s) ?? s.name));
  return goneSaid([...sheetsGone(was.model, still), ...lost.filter((t) => homes.has(t.home) || !t.home.startsWith('sheet "'))], joined);
}

/** A chart's reference, "Costs!$B$5:$B$9", as the old workbook's sheet and area; null for one that names no cells of it. */
const reader = (m: WorkbookModel) => (ref: string): { readonly on: SheetModel; readonly area: Area } | null => {
  const p = parseA1(ref.replace(/\$/gu, ""));
  const on = p.ok ? m.sheets.find((s) => s.name === p.sheet) : undefined;
  return !p.ok || on === undefined ? null : { on, area: p.range };
};

/** What the next save of ao puts right by itself, whatever else it changes, of the parts of a workbook. */
const mendedOf = (r: BookRead): string[] => mends(r.doc, r.model.sheets.flatMap((s) => s.part ?? [])).map((e) => e.part);

const bookFaults = (r: BookRead): string[] => [
  ...packageFaults(r.doc),
  ...sheetPackageStatements(r.doc, r.model).map(sheetStatementText),
  ...repairedLists(r.doc).map(({ name, detail }) => `/${name}: ${detail}`),
  ...bookStops(r),
  ...mendedOf(r).filter((part) => /\.vml$/iu.test(part)).map((part) => `${part} names prefixes it does not declare`),
];

/** Whether the workbook opens cleanly, and what puts it right where it does not. */
function opensFindings(was: BookRead | null, now: BookRead): Finding[] {
  const byAo = new Set(mendedOf(now));
  const fix = (faults: readonly string[]): string =>
    faults.every((f) => byAo.has(/^[^\s:]+/u.exec(f)?.[0] ?? "")) ? "Open it with ao and save it with any change, which puts that right" : mendOf(faults);
  return openFindings("Excel", was === null ? null : bookFaults(was), [...bookFaults(now), ...misreadParts(was?.doc ?? null, now.doc)], fix);
}

export interface BookChange {
  readonly findings: readonly Finding[];
  /** The change as the edits that would make it, for the checks a save makes of its own. */
  readonly edits: readonly SheetEdit[];
}

/** Of a sheet with no old one. */
const NO_ROWS: RowMap = { now: new Map(), moved: false };

/** What each worksheet shows that nobody sees. `old`: the sheet a new one was, null for none. */
const unseen = (was: WorkbookModel | null, now: WorkbookModel, old: (s: SheetModel) => SheetModel | undefined): Finding[] =>
  now.sheets.flatMap((s) => {
    const sheet = old(s);
    return s.kind === "worksheet" && s.state === "visible" ? faintFindings(was === null || sheet === undefined ? null : { model: was, sheet }, now, s) : [];
  });

/** The old workbook's sheets, rows and columns, each with where it is now. */
function placesNow(was: BookRead, now: BookRead): Sheets {
  const still = sheetsNow(was.model, now.model);
  const each = (find: (s: SheetModel, to: SheetModel) => RowMap): ((s: SheetModel) => RowMap) => {
    const maps = new Map<SheetModel, RowMap>();
    return (s) => {
      const had = maps.get(s) ?? find(s, still.get(s) ?? s);
      maps.set(s, had);
      return had;
    };
  };
  const rows = each(rowsNow);
  const cols = each((s, to) => colsNow(s, to, rows(s)));
  return { was: was.model, now: still, rows, cols };
}

/** The formulas that stayed as they were while the cells they read moved. */
export const stuckCells = (was: BookRead, now: BookRead): ReadonlySet<CellModel> => stuckFormulas(placesNow(was, now));

/** `was`: the workbook as it was; `joined`: one of several that `now` was joined from. */
export function bookChange(was: BookRead, now: BookRead, joined = false): BookChange {
  const x = placesNow(was, now);
  const { now: still, rows, cols } = x;
  const stayed = new Set(still.values());
  const before = new Map([...still].map(([a, b]) => [b, a] as const));
  return {
    findings: [
      ...opensFindings(was, now),
      ...shiftedIn(x, reader(was.model)),
      ...settingsLeft(x),
      ...gone(was, now, still, joined),
      // One of several documents gives the joined one its look.
      ...(joined ? [] : rebuiltFindings(was, now, x)),
      ...chartFindings(was.doc, now.doc),
      ...cellFindings(x, now.model),
      ...[...still].flatMap(([s, to]) => (s.kind === "worksheet" ? blankFindings(to, rows(s)) : [])),
      ...unseen(was.model, now.model, (s) => before.get(s)),
      ...valueless(was.model, now.model),
    ],
    edits: [
      ...[...still].flatMap(([s, to]) => (s.kind === "worksheet" ? editsOf(s, to, rows(s), cols(s)) : [])),
      ...now.model.sheets.flatMap((s) => (s.kind === "worksheet" && !stayed.has(s) ? editsOf(null, s, NO_ROWS) : [])),
    ],
  };
}

/** A workbook with no old one to go by: what is wrong in itself, as though all of it had just been written. */
export const bookAlone = (now: BookRead): BookChange => ({
  findings: [...opensFindings(null, now), ...unseen(null, now.model, () => undefined), ...valueless(null, now.model)],
  edits: now.model.sheets.flatMap((s) => (s.kind === "worksheet" ? editsOf(null, s, NO_ROWS) : [])),
});

/** `worked`: the formulas whose stored value is not the engine's (calc/stale.ts). `was`: null where no old workbook is known. */
export const bookWorked = (was: BookRead | null, now: BookRead, worked: readonly Worked[]): Finding[] => staleFindings(was?.model ?? null, now.model, worked);
