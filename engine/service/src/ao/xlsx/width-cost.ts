// What the widths a line asks for cost a sheet's print: small type where the sheet is fitted to its page across, and
// where it is not, columns pushed onto a page more across than it had. Only widths that cost nothing are asked for
// by themselves; else a line asks for the texts wrapped, or for the sheet one page wide along with the width.
import { DIGIT_PX, NARROW_DIGIT_PX, printEstimate } from "../../core/printing/index.ts";
import type { SheetModel, WorkbookModel } from "../../core/sml/index.ts";
import { once } from "../../core/sml/once.ts";
import { columnLetters } from "@agentic-office/types";
import { atWidths } from "./at-widths.ts";

/** The percent under which a print is small type. */
export const READS = 70;
/** The points of a percent by which nobody sees a print smaller: 62% beside 63%. */
const UNSEEN = 1;
/** Rows from which on a sheet is a store to filter on a screen, whose pages nobody counts. */
const STORE = 1000;
/** The pixels of a digit in Excel for Mac, LibreOffice and Excel for Windows, whose pages hold more columns in turn. */
const DIGITS = [DIGIT_PX, 7.4, NARROW_DIGIT_PX];

export type Widths = ReadonlyMap<number, number>;

export interface WidthCost {
  /** The pages across the sheet has now, where the widths make them more; null where they make its type small. */
  readonly pages: number | null;
  /** "prints", or "can print" where some programs' pages hold the columns. */
  readonly prints: string;
  /** "at about 31%, not 32%", "on 2 pages across, not 1". */
  readonly how: string;
  /** Those of the widths that cost it together with the one a line asks for, ", with D 21 and F 14"; "" where that one does alone. */
  readonly beside: string;
}

/** The sheet as a program lays it whose digits are `digit` pixels wide, in the estimate's own. */
export const asDigit = (s: SheetModel, digit: number): SheetModel =>
  digit === DIGIT_PX
    ? s
    : {
        ...s,
        defaultWidth: (s.defaultWidth * digit) / DIGIT_PX,
        cols: new Map([...s.cols].map(([col, p]) => [col, p.size === null ? p : { ...p, size: (p.size * digit) / DIGIT_PX }] as const)),
      };

type Cost = Omit<WidthCost, "beside">;

/** What the widths cost a sheet whose pages across they make more, in one program at least; null where they do so in none. */
function pagesMore(model: WorkbookModel, s: SheetModel, then: SheetModel): Cost | null {
  // The sheet as it stands is asked for with each of its columns.
  const laid = once(s, "laid as each program does", [model], () => DIGITS.map((digit) => printEstimate(model, asDigit(s, digit))));
  const grown = DIGITS.flatMap((digit, k) => {
    const [a, b] = [laid[k], printEstimate(model, asDigit(then, digit))];
    if (a === undefined) return [];
    if (b.bare.wide > a.bare.wide) return [{ now: a.bare.wide, then: b.bare.wide }];
    return b.across.length > a.across.length ? [{ now: a.across.length, then: b.across.length }] : [];
  });
  const [first] = grown;
  if (first === undefined) return null;
  return { pages: first.now, prints: grown.length === DIGITS.length ? "prints" : "can print", how: `on ${first.then} pages across, not ${first.now}` };
}

/** What the widths cost, kept: those of all columns together are asked for with each of them. */
function costOf(model: WorkbookModel, s: SheetModel, sizes: Widths): Cost | null {
  const key = [...sizes].toSorted(([a], [b]) => a - b).join(" ");
  return once(s, `cost of ${key}`, [model], () => reckoned(model, s, sizes));
}

function reckoned(model: WorkbookModel, s: SheetModel, sizes: Widths): Cost | null {
  const wider = atWidths(s, sizes);
  if (!s.print.fitWidth) return s.cells.rowNumbers().length > STORE ? null : pagesMore(model, s, wider);
  const [now, then] = [printEstimate(model, s).scale, printEstimate(model, wider).scale];
  return then < now - UNSEEN && then < READS ? { pages: null, prints: "prints", how: `at about ${then}%, not ${now}%` } : null;
}

/** What widths cost, by themselves or together with the others asked for on the sheet; null where they cost nothing. */
export function widthCost(model: WorkbookModel, s: SheetModel, own: Widths, others: Widths = new Map()): WidthCost | null {
  const all = new Map([...others, ...own]);
  const together = costOf(model, s, all);
  if (together === null) return null;
  const alone = all.size === own.size ? together : costOf(model, s, own);
  if (alone !== null) return { ...alone, beside: "" };
  const rest = [...all].filter(([col]) => !own.has(col)).toSorted(([a], [b]) => a - b).map(([col, w]) => `${columnLetters(col)} ${w}`);
  return { ...together, beside: `, with ${rest.length === 1 ? "" : `${rest.slice(0, -1).join(", ")} and `}${rest.at(-1) ?? ""}` };
}

/** Whether a sheet with those widths prints so many pages wide in type that reads. */
export function fitsWide(model: WorkbookModel, s: SheetModel, sizes: Widths, pages = 1): boolean {
  const print = { ...s.print, fitWidth: pages === 1, page: { ...s.print.page, scale: null, wide: pages === 1 ? null : pages, tall: null } };
  return printEstimate(model, { ...atWidths(s, sizes), print }).scale >= READS;
}
