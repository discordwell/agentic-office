// A workbook as it is now against the workbook as it was: what the engine's check finds in the two files, the faults a
// save looks for in what it wrote, looked for in what changed, and what the change left untrue in words.
import { bookPlaces, untrueIn } from "@agentic-office/service/ao";
import { isGap } from "@agentic-office/service/ao/xlsx";
import { untrueFindings, bookAlone, bookChange, bookWorked, type BookRead, type Finding } from "@agentic-office/service/ao/check";
import { staleWorkedOut, type StaleWorked } from "@agentic-office/service/core/calc";
import type { SheetModel, WorkbookModel } from "@agentic-office/service/core/sml";
import { formatA1 } from "@agentic-office/types";
import type { PlacedChart } from "../xlsx/charts-over.ts";
import { modelOf } from "../xlsx/layout.ts";
import { bookLeft, type Made } from "../xlsx/left-faults.ts";
import { bookOf } from "../xlsx/left-untrue.ts";
import { WORKBOOK } from "../xlsx/where.ts";
import { aoPorts } from "../ports.ts";
import { today } from "../left-untrue.ts";
import type { Limit } from "../limit.ts";
import { once, type Part } from "./parts.ts";
import { findingOf, unopened } from "./say.ts";

/** The share of the call's time left that each evaluation of a workbook may take. */
const SHARE = 3;

const a1 = (c: { readonly row: number; readonly col: number }): string =>
  formatA1({ top: c.row, bottom: c.row, left: c.col, right: c.col }, null);
const placeOf = (c: SheetModel["charts"][number]): string => (c.at === null ? "" : formatA1(c.at, null));

/** The cells that show an error, but those whose formula came to one before. */
function newErrors(was: WorkbookModel | null, now: WorkbookModel): Made["errors"] {
  const errors = (m: WorkbookModel) =>
    m.sheets.flatMap((s) =>
      s.cells.rowNumbers().flatMap((r) =>
        s.cells.row(r).flatMap((c) =>
          c.cached?.kind === "error" && !isGap(c, c.cached.e) ? [{ at: `${formatA1({ top: r, bottom: r, left: c.at.col, right: c.at.col }, s.name)}`, error: c.cached.e, cause: null, said: `${s.name} ${c.formula?.relative ?? a1(c.at)}` }] : [],
        ),
      ),
    );
  const had = new Set(was === null ? [] : errors(was).map((e) => e.said));
  return errors(now).filter((e) => !had.has(e.said));
}

/** The charts that stand where none of their name stood. */
function newCharts(was: WorkbookModel | null, now: WorkbookModel): PlacedChart[] {
  const had = new Set((was?.sheets ?? []).flatMap((s) => s.charts.map((c) => `${s.name} ${c.title ?? ""} ${placeOf(c)}`)));
  return now.sheets.flatMap((s) =>
    s.charts.flatMap((c) =>
      c.at === null || had.has(`${s.name} ${c.title ?? ""} ${placeOf(c)}`) ? [] : [{ sheet: s, n: c.n, title: c.title, at: placeOf(c) }],
    ),
  );
}

export const workedOut = async (now: BookRead, was: BookRead | null, env: NodeJS.ProcessEnv, limit: Limit): Promise<StaleWorked> => {
  const ports = aoPorts(env, null, limit);
  try {
    return await staleWorkedOut(now, was ?? now, ports.of("xlsx").calculator, Math.floor(limit.left() / SHARE));
  } finally {
    await ports.close();
  }
};

/** Whether a cell anywhere holds something else than it did, so a stored result may be stale. */
const holdsFormulas = (m: WorkbookModel): boolean =>
  m.sheets.some((s) => s.cells.rowNumbers().some((r) => s.cells.row(r).some((c) => c.formula !== null)));

/** A place without the file of the folder that writes it: `the title of Costs's chart 1 (charts.md)`. */
const plainAt = (f: Finding): Finding => ({ ...f, at: f.at.replace(/ \((?:book|charts|format|names)\.md\)/gu, "") });

/** The parts of a workbook's check. `old`: the workbook as it was, null where none is known. */
export function bookParts(old: Uint8Array | null, bytes: Uint8Array, env: NodeJS.ProcessEnv, limit: Limit): Part[] {
  const now = modelOf(bytes);
  if (typeof now === "string") return [() => [unopened("Excel", now)], () => [], () => [], () => []];
  const read = old === null ? null : modelOf(old);
  const was = typeof read === "string" ? null : read;
  const change = once(() => (was === null ? bookAlone(now) : bookChange(was, now)));
  return [
    () => change().findings,
    () => {
      const made: Made = { edits: change().edits, errors: newErrors(was?.model ?? null, now.model), charts: newCharts(was?.model ?? null, now.model) };
      const before = was?.model ?? { ...now.model, sheets: [] };
      return bookLeft({ before, after: now.model, made, states: [] }, [], WORKBOOK).map(findingOf);
    },
    async () => {
      if (change().edits.length === 0 || !holdsFormulas(now.model)) return bookWorked(now, []);
      const worked = await workedOut(now, was, env, limit);
      return worked.notRun === null ? bookWorked(now, worked.written) : null;
    },
    () => (was === null ? [] : untrueFindings(untrueIn(bookPlaces(bookOf(was), bookOf(now)), () => [], today())).map(plainAt)),
  ];
}
