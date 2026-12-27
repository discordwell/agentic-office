// A workbook as it is now against the workbook as it was: what the engine's check finds in the two files, the faults a
// save looks for in what it wrote, looked for in what changed, and what the change left untrue in words.
import { bookPlaces, untrueIn } from "@agentic-office/service/ao";
import { untrueFindings, bookAlone, bookChange, bookWorked, faintFindings, linksNowhere, lookupsBehind, newErrors, noteBoxes, sheetsNow, sheetWordsBehind, unreadXml, type BookRead, type Finding } from "@agentic-office/service/ao/check";
import { unvalued } from "@agentic-office/service/ao/xlsx";
import { xmlSize } from "@agentic-office/service/core";
import { keyOf, staleWorkedOut, unknownIn, type StaleWorked } from "@agentic-office/service/core/calc";
import type { CellModel, WorkbookModel } from "@agentic-office/service/core/sml";
import { formatA1 } from "@agentic-office/types";
import { bookLeft, type Made } from "../xlsx/left-faults.ts";
import { bookOf } from "../xlsx/left-untrue.ts";
import { WORKBOOK } from "../xlsx/where.ts";
import { aoPorts, type Ports } from "../ports.ts";
import { today } from "../left-untrue.ts";
import type { Limit } from "../limit.ts";
import { bareCols } from "./book-bare-cols.ts";
import { leftLooks } from "./book-left-look.ts";
import { listOrderFindings } from "./book-list-order.ts";
import { misread } from "./book-misread.ts";
import { lostBold } from "./book-lost-bold.ts";
import { plainTotals } from "./book-plain-totals.ts";
import { bareRows } from "./book-bare-rows.ts";
import { chartReads } from "./book-chart-reads.ts";
import { bookCharts } from "./book-charts.ts";
import { errorCauses } from "./book-error-cause.ts";
import { chartTexts } from "./book-chart-texts.ts";
import { circles, circlesNow, readInCircles } from "./book-circles.ts";
import { cutAsBefore, cutSince } from "./book-cut.ts";
import { copiedSheets, sinceCopied } from "./book-copied-sheet.ts";
import { countedTwice } from "./book-counted-twice.ts";
import { oddDates, ofOddDates } from "./book-date-form.ts";
import { daysAsWords } from "./book-days-as-words.ts";
import { emptyFirst } from "./book-empty-first.ts";
import { endsAbove } from "./book-ends-above.ts";
import { farRows } from "./book-far-rows.ts";
import { besideFilter } from "./book-beside-filter.ts";
import { filterBehind } from "./book-filter-behind.ts";
import { firstAlone } from "./book-first-alone.ts";
import { fixedSpill } from "./book-fixed-spill.ts";
import { frozenHigh } from "./book-frozen-high.ts";
import { groupedSheets } from "./book-grouped.ts";
import { lostInReading } from "./book-lost-in-reading.ts";
import { lostSentences } from "./book-lost-sentence.ts";
import { listsShort } from "./book-list-grown.ts";
import { listsOpen } from "./book-lists-open.ts";
import { longNumbers } from "./book-long-numbers.ts";
import { looksBehind } from "./book-looks-behind.ts";
import { lowRows } from "./book-low.ts";
import { minusForms } from "./book-minus.ts";
import { nextSheetFindings } from "./book-next-sheet.ts";
import { otherKind } from "./book-name-kind.ts";
import { newHidden } from "./book-new-hidden.ts";
import { notesTyped } from "./book-note-typed.ts";
import { oddFormulas } from "./book-odd-formulas.ts";
import { offRules } from "./book-off-rules.ts";
import { columnsOnce, narrowedIn } from "./book-once.ts";
import { oneCells, takesOneCell } from "./book-one-cell.ts";
import { offRowsInBook } from "./off-totals.ts";
import { cellsOn } from "./book-places.ts";
import { unprefixed } from "./book-prefix.ts";
import { tableColumns } from "./book-table-columns.ts";
import { unreadFormulas } from "./book-unread.ts";
import { unreadRules } from "./book-unread-rules.ts";
import { filledPlain } from "./book-filled-form.ts";
import { headMoney } from "./book-head-money.ts";
import { plainNumbers } from "./book-number-form.ts";
import { printed } from "./book-print.ts";
import { programWords } from "./book-program-words.ts";
import { rawDays } from "./book-raw-days.ts";
import { edgesOver } from "./book-edge-texts.ts";
import { strayFaces } from "./book-faces.ts";
import { otherFaces } from "./book-other-face.ts";
import { errorWords, unstyled } from "./book-resaved.ts";
import { putTwiceInBook } from "./book-put-twice.ts";
import { rawShares } from "./book-raw-shares.ts";
import { rowCounters } from "./book-row-counter.ts";
import { rowsOff } from "./book-rows-off.ts";
import { choicesAmiss } from "./book-choices-amiss.ts";
import { coloursAmiss } from "./book-colours-amiss.ts";
import { rulesRowOff } from "./book-rule-row-off.ts";
import { shortRules } from "./book-short-rules.ts";
import { smallHeads } from "./book-small-heads.ts";
import { uncounted } from "./book-uncounted.ts";
import { strips } from "./book-strips.ts";
import { shortRows } from "./book-short-rows.ts";
import { plusTotals } from "./book-plus-totals.ts";
import { shortSums } from "./book-short-totals.ts";
import { splitLabels } from "./book-split-rows.ts";
import { stayedCells } from "./book-stayed-cells.ts";
import { textFigures } from "./book-text-figures.ts";
import { typedSums } from "./book-typed-sums.ts";
import { typedTotals } from "./book-typed-totals.ts";
import { underTotal } from "./book-under-total.ts";
import { unmarkedSheets } from "./book-unmarked-sheets.ts";
import { wholePercents } from "./book-whole-percents.ts";
import { runsFirst } from "./book-width-runs.ts";
import { givenBooks } from "./given.ts";
import { labelGone } from "./label-gone.ts";
import { insideWordsInBook } from "./inside-words.ts";
import { stuttersInBook } from "./stutter.ts";
import { linksApartInBook } from "./links-apart.ts";
import { foundBy, once, type BookLook, type Finder, type Names, type Part } from "./parts.ts";
import { numberedAs, readBook } from "./read-book.ts";
import { findingOf, unread } from "./say.ts";
import { notesSigned } from "./signed-words.ts";
import { wordLooks } from "./book-word-looks.ts";
import { isWords, wordsAsFormulas } from "./book-words-formula.ts";
import { wrongDaysInBook } from "./wrong-days.ts";

/** The share of the call's time left that each evaluation of a workbook may take. */
const SHARE = 3;
/** The most bytes of a workbook's XML that the finders look at in a second or so. */
const BESIDE = 1_500_000;

const a1 = (c: { readonly row: number; readonly col: number }): string =>
  formatA1({ top: c.row, bottom: c.row, left: c.col, right: c.col }, null);

/** The cells that show an error now and showed none, as a save's own checks read them, but those that ao works out where the program that saved the file could not, and those of a circle, which is named as one. */
async function errorsNow(was: WorkbookModel | null, now: BookRead, worked: () => Promise<StaleWorked>, round: () => Promise<ReadonlySet<string>>): Promise<Made["errors"]> {
  const all = newErrors(was, now).filter(({ cell }) => !takesOneCell(cell) && !isWords(now.model, cell));
  if (all.length === 0) return [];
  const comes = new Set((await worked()).written.filter((w) => w.now.kind !== "error").map((w) => keyOf(w.at)));
  const inCircles = await round();
  const errors = all.filter(({ cell }) => !comes.has(keyOf(cell.at)) && !inCircles.has(keyOf(cell.at)));
  const causeOf = errorCauses(was, now.model, errors.map((e) => e.cell));
  return errors.map(({ sheet, cell, error }) => ({
    at: formatA1({ top: cell.at.row, bottom: cell.at.row, left: cell.at.col, right: cell.at.col }, sheet.name),
    ...{ error, cause: causeOf(cell, error), said: `${sheet.name} ${cell.formula?.relative ?? a1(cell.at)}` },
  }));
}

/** The workbook as it was, each sheet under the name it has now: one that was only renamed holds the same values. */
function underNames(was: BookRead, now: BookRead): BookRead {
  const names = new Map([...sheetsNow(was.model, now.model)].flatMap(([old, s]) => (old.name === s.name ? [] : [[old, s.name] as const])));
  return names.size === 0 ? was : { ...was, model: { ...was.model, sheets: was.model.sheets.map((s) => ({ ...s, name: names.get(s) ?? s.name })) } };
}

export const workedOut = async (now: BookRead, was: BookRead | null, env: NodeJS.ProcessEnv, limit: Limit, ports: Ports = aoPorts(env, null, limit)): Promise<StaleWorked> => {
  try {
    return await staleWorkedOut(now, was === null ? now : underNames(was, now), ports.of("xlsx").calculator, Math.floor(limit.left() / SHARE));
  } finally {
    await ports.close();
  }
};

const someFormula = (m: WorkbookModel, is: (stored: string) => boolean): boolean =>
  m.sheets.some((s) => s.cells.rowNumbers().some((r) => s.cells.row(r).some((c) => c.formula !== null && is(c.formula.stored))));
const holdsFormulas = (m: WorkbookModel): boolean => someFormula(m, () => true);
/** Whether a formula calls a function that the program which saved the file did not know. */
const holdsUnknown = (m: WorkbookModel): boolean => someFormula(m, (stored) => unknownIn(stored).length > 0);

/** A place without the file of the folder that writes it: `the title of Costs's chart 1 (charts.md)`. */
const isTwice = ({ key }: Finding): boolean => key.startsWith("untrue column twice ");
/** Whether no sheet has whole rows twice where a finding names a number of theirs that stands twice. */
const notPutTwice = (told: readonly Finding[]) => (f: Finding): boolean => !isTwice(f) || !told.some((t) => /^sheet "(.*)", rows? /u.exec(t.at)?.[1] === f.at.replace(/![A-Z]+\d+ \(.*$/su, "").replace(/^'(.*)'$/u, "$1"));
const plainAt = (f: Finding): Finding => ({ ...f, at: f.at.replace(/ \((?:book|charts|format|names)\.md\)/gu, "") });

/** The finders in files of their own, a line each. */
const lookups: Finder<BookLook> = ({ was, now }) => [...(was === null ? [] : [...lookupsBehind(was.model, now.model, cellsOn), ...sheetWordsBehind(was.model, now.model, cellsOn)]), ...linksNowhere(was?.model ?? null, now.model, cellsOn)];
const FINDERS: readonly Finder<BookLook>[] = [emptyFirst, notesSigned, notesTyped, groupedSheets, lostSentences, lostInReading, insideWordsInBook, stuttersInBook, linksApartInBook, unreadFormulas, wordsAsFormulas, tableColumns, unreadRules, unprefixed, besideFilter, circles, oneCells, firstAlone, fixedSpill, shortSums, plusTotals, shortRows, countedTwice, misread, putTwiceInBook, underTotal, farRows, typedTotals, typedSums, endsAbove, shortRules, rulesRowOff, coloursAmiss, choicesAmiss, oddFormulas, offRules, uncounted, rowsOff, lookups, filterBehind, looksBehind, stayedCells, listsShort, listsOpen, errorWords, unstyled, strayFaces, otherFaces, textFigures, daysAsWords, copiedSheets, nextSheetFindings, wholePercents, rawShares, longNumbers, rawDays, oddDates, minusForms, headMoney, plainNumbers, filledPlain, bareRows, newHidden, offRowsInBook, bareCols, plainTotals, lostBold, leftLooks, listOrderFindings, ({ was, now }) => noteBoxes(was, now, cellsOn), rowCounters, programWords, cutSince, strips, lowRows, frozenHigh, splitLabels, edgesOver, printed, smallHeads, unmarkedSheets, wordLooks, wrongDaysInBook, ({ was, now }) => labelGone("workbook", was?.doc ?? null, now.doc)];

/** The parts of a workbook's check. `old`: the workbook as it was, null where none is known. */
export function bookParts(old: Uint8Array | null, bytes: Uint8Array, env: NodeJS.ProcessEnv, limit: Limit, joined = false, names?: Names): Part[] {
  const opened = readBook(bytes);
  const own = typeof opened === "string" ? opened : (unreadXml(opened.doc) ?? opened);
  if (typeof own === "string") return [() => [unread("Excel", own)], () => [], () => [], () => [], () => []];
  const read = old === null ? null : readBook(old);
  const was = typeof read === "string" ? null : read;
  const now = was === null ? own : numberedAs(was, own);
  const changeOf = (from: BookRead | null): ReturnType<typeof bookAlone> => (from === null ? bookAlone(now) : bookChange(from, now, joined));
  const change = once(() => changeOf(was));
  /** Whether what the formulas come to is asked for: a change may have left a stored value stale, or a cell has none. */
  const isAsked = once(() => holdsFormulas(now.model) && (change().edits.length > 0 || unvalued(now.model).count > (was === null ? 0 : unvalued(was.model).count) || holdsUnknown(now.model) || newErrors(was?.model ?? null, now).length > 0));
  const ports = once(() => aoPorts(env, null, limit));
  const worked = once(() => workedOut(now, was, env, limit, ports()));
  let narrowed: ReadonlyMap<string, string> = new Map();
  const lookFrom = (from: BookRead | null): BookLook => {
    const own = from === was ? change : once(() => changeOf(from));
    return { was: from, now, bytes: { was: old, now: bytes }, env, limit, worked, file: names?.file ?? null, edits: () => own().edits };
  };
  return [
    async () => {
      if (!joined && isAsked()) ports().startCalc();
      return [...otherKind(was, now, names), ...change().findings, ...(await sinceCopied(was, now, async (from) => faintFindings(from?.model ?? null, now.model, () => givenBooks(env))))];
    },
    async () => {
      // The finders look while the engine works. Of a large workbook they would take the time that it is given.
      if (!joined && isAsked() && [bytes, old].every((b) => b === null || (xmlSize(b) ?? 0) <= BESIDE)) void worked().catch(() => undefined);
      const found = await sinceCopied(was, now, (from) => foundBy(FINDERS, lookFrom(from)));
      narrowed = narrowedIn(found);
      return runsFirst(now, found);
    },
    async () =>
      sinceCopied(was, now, async (from) => {
        const look = lookFrom(from);
        const made: Made = { edits: look.edits(), errors: await errorsNow(from?.model ?? null, now, worked, () => readInCircles(look)), charts: [], texts: [] };
        const before = from?.model ?? { ...now.model, sheets: [] };
        const wrongForm = ofOddDates(look);
        const left = bookLeft({ before, after: now.model, made, states: [] }, [], WORKBOOK).filter((f) => !cutAsBefore(look, f) && !wrongForm(f));
        return [...runsFirst(now, columnsOnce(now.model, left, narrowed).map(findingOf)), ...(await foundBy([chartTexts, bookCharts, chartReads], look))];
      }),
    async () => {
      if (!isAsked()) return [];
      const { notRun, written } = await worked();
      const cellOf = ({ at }: (typeof written)[number]): CellModel | undefined => now.model.sheets.find((s) => s.key === at.sheet)?.cells.get(at.row, at.col);
      const own = written.filter((w) => !takesOneCell(cellOf(w)));
      const isRound = (await circlesNow(lookFrom(was))).length > 0;
      const found = await sinceCopied(was, now, async (from) => bookWorked(from, now, own, notRun === null, isRound));
      return notRun !== null && found.length === 0 ? null : found;
    },
    () => {
      const found = was === null ? [] : untrueFindings(untrueIn({ ...bookPlaces(bookOf(was), bookOf(now)), names }, () => [], today())).map(plainAt);
      return found.some(isTwice) ? found.filter(notPutTwice(putTwiceInBook(lookFrom(was)))) : found;
    },
  ];
}
