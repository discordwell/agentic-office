// A workbook as it is now against the workbook as it was: what the engine's check finds in the two files, the faults a
// save looks for in what it wrote, looked for in what changed, and what the change left untrue in words.
import { bookPlaces, untrueIn, type FileNames } from "@agentic-office/service/ao";
import { untrueFindings, bookAlone, bookChange, bookWorked, faintFindings, newErrors, unreadXml, type BookRead, type Finding } from "@agentic-office/service/ao/check";
import { unvalued } from "@agentic-office/service/ao/xlsx";
import { staleWorkedOut, type StaleWorked } from "@agentic-office/service/core/calc";
import type { CellModel, WorkbookModel } from "@agentic-office/service/core/sml";
import { formatA1 } from "@agentic-office/types";
import { bookLeft, type Made } from "../xlsx/left-faults.ts";
import { bookOf } from "../xlsx/left-untrue.ts";
import { WORKBOOK } from "../xlsx/where.ts";
import { aoPorts } from "../ports.ts";
import { today } from "../left-untrue.ts";
import type { Limit } from "../limit.ts";
import { bareCols } from "./book-bare-cols.ts";
import { bareRows } from "./book-bare-rows.ts";
import { bookCharts } from "./book-charts.ts";
import { chartTexts } from "./book-chart-texts.ts";
import { circles } from "./book-circles.ts";
import { cutAsBefore, cutSince } from "./book-cut.ts";
import { copiedSheets, sinceCopied } from "./book-copied-sheet.ts";
import { oddDates, ofOddDates } from "./book-date-form.ts";
import { daysAsWords } from "./book-days-as-words.ts";
import { endsAbove } from "./book-ends-above.ts";
import { firstAlone } from "./book-first-alone.ts";
import { groupedSheets } from "./book-grouped.ts";
import { lostSentences } from "./book-lost-sentence.ts";
import { listsOpen } from "./book-lists-open.ts";
import { lowRows } from "./book-low.ts";
import { minusForms } from "./book-minus.ts";
import { oddFormulas } from "./book-odd-formulas.ts";
import { offRules } from "./book-off-rules.ts";
import { columnsOnce } from "./book-once.ts";
import { oneCells, takesOneCell } from "./book-one-cell.ts";
import { unprefixed } from "./book-prefix.ts";
import { unreadFormulas } from "./book-unread.ts";
import { unreadRules } from "./book-unread-rules.ts";
import { plainNumbers } from "./book-number-form.ts";
import { printed } from "./book-print.ts";
import { programWords } from "./book-program-words.ts";
import { rawDays } from "./book-raw-days.ts";
import { edgesOver } from "./book-edge-texts.ts";
import { strayFaces } from "./book-faces.ts";
import { errorWords, unstyled } from "./book-resaved.ts";
import { shortRules } from "./book-short-rules.ts";
import { smallHeads } from "./book-small-heads.ts";
import { strips } from "./book-strips.ts";
import { shortSums } from "./book-short-totals.ts";
import { splitLabels } from "./book-split-rows.ts";
import { textFigures } from "./book-text-figures.ts";
import { typedTotals } from "./book-typed-totals.ts";
import { underTotal } from "./book-under-total.ts";
import { wholePercents } from "./book-whole-percents.ts";
import { runsFirst } from "./book-width-runs.ts";
import { givenBooks } from "./given.ts";
import { labelGone } from "./label-gone.ts";
import { foundBy, once, type BookLook, type Finder, type Part } from "./parts.ts";
import { numberedAs, readBook } from "./read-book.ts";
import { findingOf, unread } from "./say.ts";
import { notesSigned } from "./signed-words.ts";
import { wordLooks } from "./book-word-looks.ts";
import { wrongDaysInBook } from "./wrong-days.ts";

/** The share of the call's time left that each evaluation of a workbook may take. */
const SHARE = 3;

const a1 = (c: { readonly row: number; readonly col: number }): string =>
  formatA1({ top: c.row, bottom: c.row, left: c.col, right: c.col }, null);

/** The cells that show an error now and showed none, as a save's own checks read them. */
const errorsNow = (was: WorkbookModel | null, now: BookRead): Made["errors"] =>
  newErrors(was, now).filter(({ cell }) => !takesOneCell(cell)).map(({ sheet, cell, error }) => ({
    at: formatA1({ top: cell.at.row, bottom: cell.at.row, left: cell.at.col, right: cell.at.col }, sheet.name),
    ...{ error, cause: null, said: `${sheet.name} ${cell.formula?.relative ?? a1(cell.at)}` },
  }));

export const workedOut = async (now: BookRead, was: BookRead | null, env: NodeJS.ProcessEnv, limit: Limit): Promise<StaleWorked> => {
  const ports = aoPorts(env, null, limit);
  try {
    return await staleWorkedOut(now, was ?? now, ports.of("xlsx").calculator, Math.floor(limit.left() / SHARE));
  } finally {
    await ports.close();
  }
};

const holdsFormulas = (m: WorkbookModel): boolean =>
  m.sheets.some((s) => s.cells.rowNumbers().some((r) => s.cells.row(r).some((c) => c.formula !== null)));

/** A place without the file of the folder that writes it: `the title of Costs's chart 1 (charts.md)`. */
const plainAt = (f: Finding): Finding => ({ ...f, at: f.at.replace(/ \((?:book|charts|format|names)\.md\)/gu, "") });

/** The finders in files of their own, a line each. */
const FINDERS: readonly Finder<BookLook>[] = [notesSigned, groupedSheets, lostSentences, unreadFormulas, unreadRules, unprefixed, circles, oneCells, firstAlone, shortSums, underTotal, typedTotals, endsAbove, shortRules, oddFormulas, offRules, listsOpen, errorWords, unstyled, strayFaces, textFigures, daysAsWords, copiedSheets, wholePercents, rawDays, oddDates, minusForms, plainNumbers, bareRows, bareCols, programWords, cutSince, strips, lowRows, splitLabels, edgesOver, printed, smallHeads, wordLooks, wrongDaysInBook, ({ was, now }) => labelGone("workbook", was?.doc ?? null, now.doc)];

/** The parts of a workbook's check. `old`: the workbook as it was, null where none is known. */
export function bookParts(old: Uint8Array | null, bytes: Uint8Array, env: NodeJS.ProcessEnv, limit: Limit, joined = false, names?: FileNames): Part[] {
  const opened = readBook(bytes);
  const own = typeof opened === "string" ? opened : (unreadXml(opened.doc) ?? opened);
  if (typeof own === "string") return [() => [unread("Excel", own)], () => [], () => [], () => [], () => []];
  const read = old === null ? null : readBook(old);
  const was = typeof read === "string" ? null : read;
  const now = was === null ? own : numberedAs(was, own);
  const changeOf = (from: BookRead | null): ReturnType<typeof bookAlone> => (from === null ? bookAlone(now) : bookChange(from, now, joined));
  const change = once(() => changeOf(was));
  const worked = once(() => workedOut(now, was, env, limit));
  const lookFrom = (from: BookRead | null): BookLook => {
    const own = from === was ? change : once(() => changeOf(from));
    return { was: from, now, bytes: { was: old, now: bytes }, env, limit, worked, edits: () => own().edits };
  };
  return [
    async () => [...change().findings, ...(await sinceCopied(was, now, async (from) => faintFindings(from?.model ?? null, now.model, () => givenBooks(env))))],
    async () => runsFirst(now, await sinceCopied(was, now, (from) => foundBy(FINDERS, lookFrom(from)))),
    async () =>
      sinceCopied(was, now, async (from) => {
        const look = lookFrom(from);
        const made: Made = { edits: look.edits(), errors: errorsNow(from?.model ?? null, now), charts: [], texts: [] };
        const before = from?.model ?? { ...now.model, sheets: [] };
        const wrongForm = ofOddDates(look);
        const left = bookLeft({ before, after: now.model, made, states: [] }, [], WORKBOOK).filter((f) => !cutAsBefore(look, f) && !wrongForm(f));
        return [...runsFirst(now, columnsOnce(now.model, left).map(findingOf)), ...(await foundBy([chartTexts, bookCharts], look))];
      }),
    async () => {
      const lost = unvalued(now.model).count > (was === null ? 0 : unvalued(was.model).count);
      if (!holdsFormulas(now.model) || (change().edits.length === 0 && !lost)) return [];
      const { notRun, written } = await worked();
      const cellOf = ({ at }: (typeof written)[number]): CellModel | undefined => now.model.sheets.find((s) => s.key === at.sheet)?.cells.get(at.row, at.col);
      const own = written.filter((w) => !takesOneCell(cellOf(w)));
      const found = await sinceCopied(was, now, async (from) => bookWorked(from, now, own, notRun === null));
      return notRun !== null && found.length === 0 ? null : found;
    },
    () => (was === null ? [] : untrueFindings(untrueIn({ ...bookPlaces(bookOf(was), bookOf(now)), names }, () => [], today())).map(plainAt)),
  ];
}
