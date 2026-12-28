// A workbook as it is now against the workbook as it was, part by part: what is gone, what its rules find, its errors and
// charts, what its formulas come to, and the words and figures that the change left as they were.
import { bookPlaces, untrueIn, type Book, type FileNames } from "../index.ts";
import { bookAlone, bookChange, bookWorked, faintFindings, newErrors, sheetsNow, untrueFindings, type BookRead, type Finding } from "../check/index.ts";
import { unvalued } from "../xlsx/index.ts";
import type { Calculator } from "@agentic-office/contracts";
import { keyOf, staleWorkedOut, unknownIn, type StaleWorked } from "../../core/calc/index.ts";
import { marksOf, marksText } from "../../core/sheet-write/index.ts";
import type { CellModel, WorkbookModel } from "../../core/sml/index.ts";
import { formatA1 } from "@agentic-office/types";
import { chartReads } from "./book-chart-reads.ts";
import { chartTexts } from "./book-chart-texts.ts";
import { bookCharts } from "./book-charts.ts";
import { circlesNow, readInCircles } from "./book-circles.ts";
import { sinceCopied } from "./book-copied-sheet.ts";
import { cutAsBefore } from "./book-cut.ts";
import { ofOddDates } from "./book-date-form.ts";
import { errorCauses } from "./book-error-cause.ts";
import { columnsOnce, narrowedIn } from "./book-once.ts";
import { takesOneCell } from "./book-one-cell.ts";
import { putTwiceInBook } from "./book-put-twice.ts";
import { runsFirst } from "./book-width-runs.ts";
import { isWords } from "./book-words-formula.ts";
import { bookLeft, type Made } from "./left-faults.ts";
import { type Beside, once, type BookLook, type Finder } from "./look.ts";
import { written } from "./pdf-ticks.ts";
import { findingOf, some } from "./say.ts";
import { WORKBOOK } from "./where.ts";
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

/** What its formulas come to where the file holds no value or a stale one, worked out within `ms`. */
export const workedOut = (now: BookRead, was: BookRead | null, calculator: Calculator, ms: number): Promise<StaleWorked> =>
  staleWorkedOut(now, was === null ? now : underNames(was, now), calculator, ms);

/** A workbook's words by their places: its cells, and its pages' headers and footers. */
export const bookOf = ({ doc, model }: Pick<BookRead, "doc" | "model">): Book => ({
  model,
  marks: (sheet) => {
    const marks = marksOf(doc, sheet);
    // Its left, middle and right parts as one line, in which a figure is looked for.
    return marks === null ? null : marksText(marks.replace(/&amp;[LCR]/gu, " "));
  },
});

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

/** What one part finds; null where it did not come to an end. */
export type Part = () => Promise<readonly Finding[] | null> | readonly Finding[] | null;

export interface BookAsked<L extends BookLook> {
  /** The workbook as it is, its sheets numbered as those of the one it was. */
  readonly now: BookRead;
  readonly was: BookRead | null;
  readonly bytes: BookLook["bytes"];
  /** Another version was put into it: what that one holds is no change of its own. */
  readonly joined: boolean;
  readonly names?: FileNames | undefined;
  readonly beside: Beside;
  /** "2027-03-02", as sentences say what is past. */
  readonly today: string;
  readonly worked: () => Promise<StaleWorked>;
  /** Each part's own beside the rules here, by who has a machine: what looks at more than the two files. */
  readonly rules: readonly Finder<L>[];
  readonly look: (own: BookLook) => L;
  readonly run: (rules: readonly Finder<L>[], at: L) => Promise<Finding[]>;
}

/** The five parts, and whether what the formulas come to is asked for. */
export function bookParts<L extends BookLook>({ now, was, bytes, joined, names, beside, today, worked, rules, look, run }: BookAsked<L>): { readonly parts: readonly [Part, Part, Part, Part, Part]; readonly isAsked: () => boolean } {
  const changeOf = (from: BookRead | null): ReturnType<typeof bookAlone> => (from === null ? bookAlone(now) : bookChange(from, now, joined));
  const change = once(() => changeOf(was));
  /** A change may have left a stored value stale, or a cell has none. */
  const isAsked = once(() => holdsFormulas(now.model) && (change().edits.length > 0 || unvalued(now.model).count > (was === null ? 0 : unvalued(was.model).count) || holdsUnknown(now.model) || newErrors(was?.model ?? null, now).length > 0));
  let narrowed: ReadonlyMap<string, string> = new Map();
  const lookFrom = (from: BookRead | null): L => {
    const own = from === was ? change : once(() => changeOf(from));
    return look({ was: from, now, bytes, worked, beside, edits: () => own().edits });
  };
  const parts: readonly [Part, Part, Part, Part, Part] = [
    async () => [...change().findings, ...(await sinceCopied(was, now, async (from) => faintFindings(from?.model ?? null, now.model, beside.books)))],
    async () => {
      const found = await sinceCopied(was, now, (from) => run(rules, lookFrom(from)));
      narrowed = narrowedIn(found);
      return runsFirst(now, found);
    },
    async () =>
      sinceCopied(was, now, async (from) => {
        const at = lookFrom(from);
        const made: Made = { edits: at.edits(), errors: await errorsNow(from?.model ?? null, now, worked, () => readInCircles(at)), charts: [], texts: [] };
        const before = from?.model ?? { ...now.model, sheets: [] };
        const wrongForm = ofOddDates(at);
        const left = bookLeft({ before, after: now.model, made, states: [] }, [], WORKBOOK).filter((f) => !cutAsBefore(at, f) && !wrongForm(f));
        return [...runsFirst(now, columnsOnce(now.model, left, narrowed).map(findingOf)), ...(await run([chartTexts, bookCharts, chartReads], at))];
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
      const found = was === null ? [] : untrueFindings(untrueIn({ ...bookPlaces(bookOf(was), bookOf(now)), names }, () => [], today)).map(plainAt);
      return found.some(isTwice) ? found.filter(notPutTwice(putTwiceInBook(lookFrom(was)))) : found;
    },
  ];
  return { parts, isAsked };
}
