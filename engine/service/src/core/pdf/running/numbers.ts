// The figures of a file's running lines that count its pages, "Page 2 of 4" or "- 2 -", and how they go on once pages
// are put in: a page's own by its place among those that are counted with it, the count by how many there are.
import { isPageNumber } from "../read/kinds.ts";

/** Which of a line's figures, from 0, is the page's own number and which the count of pages; null for none. */
export interface Slots {
  readonly page: number | null;
  readonly total: number | null;
}
const NONE: Slots = { page: null, total: null };

const figures = (text: string): number[] => (text.match(/\d+/gu) ?? []).map(Number);
export const figureAt = (text: string, k: number): number => figures(text)[k] ?? 0;
/** What stands before figure `k` of a text, between it and the next one, and all after it. */
function round(text: string, k: number): { readonly before: string; readonly between: string; readonly after: string } {
  const all = [...text.matchAll(/\d+/gu)];
  const [at, next] = [all[k], all[k + 1]];
  if (at === undefined) return { before: text, between: "", after: "" };
  const end = at.index + at[0].length;
  return { before: text.slice(0, at.index), between: text.slice(end, next?.index ?? end), after: text.slice(end) };
}

const WORD = /(?:^|[^\p{L}])(?:p{1,2}\.?|pg\.?|page|seite|s\.|página|pagina|pág\.?|sida|side|strona|str\.|стр\.?|страница|sivu|oldal|第)\s*$/iu;
const [OPENS, SHUTS] = [/(?:^|[|·•–—]|\s[-/])\s*$/u, /^\s*(?:$|[|·•–—]|[-/]\s)/u];
/** Whether figure `k` of a text reads as a page's number, by the word before it or as it stands alone. */
function reads(text: string, k: number): boolean {
  const { before, after } = round(text, k);
  return isPageNumber(text) || WORD.test(before) || (OPENS.test(before) && SHUTS.test(after));
}

interface Shown {
  readonly text: string;
  readonly was: number;
}

/**
 * The figures of `line` that count pages, as the pages it stands on, `mates` in their order, show them: one goes up by
 * one from page to page, and what follows it is the count. `marked`: the file itself says the line runs.
 */
export function slotsOf(line: Shown, mates: readonly Shown[], file: { readonly count: number; readonly marked: boolean }): Slots {
  const own = figures(line.text);
  const goesOn = (k: number): boolean => {
    const steps = mates.slice(1).map((m, n) => {
      const before = mates[n] ?? m;
      return figureAt(m.text, k) - figureAt(before.text, k) === m.was - before.was;
    });
    return steps.length > 0 && steps.filter((x) => !x).length <= 0.2 * steps.length;
  };
  const countAt = (k: number): number | null => {
    const [n, all] = [own[k] ?? 0, own[k + 1]];
    const counts = all === file.count || all === file.count + n - line.was;
    return counts && round(line.text, k).between.length <= 8 ? k + 1 : null;
  };
  for (let k = 0; k < own.length; k++) {
    const total = countAt(k);
    if (mates.length > 1 ? goesOn(k) && (file.marked || total !== null || reads(line.text, k)) : own[k] === line.was && total !== null)
      return { page: k, total };
  }
  return NONE;
}

/** A text with its figures that count pages as they are now. */
export function counted(text: string, slots: Slots, now: { readonly page: number; readonly total: number }): string {
  let k = -1;
  const as = (n: number, d: string): string => String(n).padStart(d.startsWith("0") ? d.length : 0, "0");
  return text.replace(/\d+/gu, (d) => {
    k++;
    return k === slots.page ? as(now.page, d) : k === slots.total ? as(now.total, d) : d;
  });
}
