// The last lines of a deck's save: each fault of the whole deck that is new since ao open and still there, said here
// alone. The sure ones come first; like ones of many pieces, as a translated deck has whose face is not here, are one
// line: the first in full, and how many more there are on which slides.
import type { Standing } from "./faults.ts";
import { isSure } from "@agentic-office/deck/overlaps";

/** The words and places a save took out of the file that the folder still holds (lost.ts), each a line of its own. */
const LOST =
  "Words and places this save took out of the file that the folder still holds (a reply that calls the work done answers each one: write its line so a save takes it, or delete it):";

/** More like faults than this are one line. */
const MANY = 3;

/** What faults said alike share: the kind of piece and what is wrong, with the figures too where they are sure. */
function likeness(f: Standing): string {
  const text = `${f.piece}: ${f.text}`.replace(/\{[a-z0-9]+\} ?/gu, "");
  return isSure(f.text) ? text : text.replace(/ at x [^,]*/gu, "").replace(/\d+(?:\.\d+)?/gu, "N");
}

/** Slide numbers as "2, 4 and 6 to 9". */
function slidesText(numbers: readonly number[]): string {
  const runs: [number, number][] = [];
  for (const n of [...new Set(numbers)].sort((a, b) => a - b)) {
    const run = runs.at(-1);
    if (run !== undefined && run[1] === n - 1) run[1] = n;
    else runs.push([n, n]);
  }
  const parts = runs.flatMap(([a, b]) => (b === a ? [`${a}`] : b === a + 1 ? [`${a}`, `${b}`] : [`${a} to ${b}`]));
  const all = parts.length === 1 ? parts.join("") : `${parts.slice(0, -1).join(", ")} and ${parts.at(-1) ?? ""}`;
  return `slide${parts.length === 1 && !all.includes(" to ") ? "" : "s"} ${all}`;
}

const slideOf = (f: Standing): number | null => {
  const n = /^slides\/(\d+)/u.exec(f.file)?.[1];
  return n === undefined ? null : Number(n);
};

/** Each last line with the faults it names. */
export interface FaultLine {
  readonly text: string;
  readonly of: readonly Standing[];
}

const lineOf = (f: Standing): string => `${f.file} line ${f.line} ${f.piece}: ${f.text}${f.mark}`;

/** The faults as a save's last lines name them. */
export function faultLines(standing: readonly Standing[]): FaultLine[] {
  const alike = [...Map.groupBy(standing, (f) => (slideOf(f) === null ? lineOf(f) : `${likeness(f)}${f.mark}`)).values()];
  const lines = alike.flatMap((of): FaultLine[] => {
    const [first, ...rest] = of;
    if (first === undefined || of.length <= MANY) return of.map((f) => ({ text: lineOf(f), of: [f] }));
    const on = slidesText(rest.flatMap((f) => slideOf(f) ?? []));
    return [{ text: `${lineOf(first)}; ${rest.length} more like it, on ${on}`, of }];
  });
  const at = new Map(standing.map((f, i) => [f, i] as const));
  const place = ({ of: [f] }: FaultLine): number =>
    f === undefined ? 0 : (at.get(f) ?? 0) + (isSure(f.text) ? 0 : standing.length);
  return lines.sort((a, b) => place(a) - place(b));
}

/** Whether a line of a receipt's list of new flags is on a fault that the save's last lines name. */
export function namedLast(standing: readonly Standing[]): (line: string) => boolean {
  const last = new Set(standing.map((f) => `- ${f.file} ${f.piece}: ${f.flag}`));
  return (line) => last.has(line.replace(/^(- \S+) line \d+ /u, "$1 ").replace(/ \(new with this save\)$/u, ""));
}

/**
 * A save's last lines: the faults; when there are none, one line that says so, of these kinds alone when the receipt
 * above lists a new ⚑ that asks for an answer (`flagged`; a wrap that may stay asks for none) or `lost` names what the
 * save took out of the file, which follows.
 */
export function stillOpen(faults: readonly FaultLine[], flagged: boolean, lost: readonly string[]): string[] {
  const out = (lines: readonly string[]): string[] => (lost.length === 0 ? [...lines] : [...lines, LOST, ...lost]);
  if (faults.length > 0)
    return out([
      "Faults new since ao open that the file still has, on any slide (a reply that calls the work done answers each one):",
      ...faults.map((f) => `- ${f.text}`),
    ]);
  if (!flagged && lost.length === 0) return out([NO_FAULT]);
  return out([flagged ? `${NO_OVERFLOW}; each new ⚑ listed above is still to answer.` : `${NO_OVERFLOW}.`]);
}

export const NO_FAULT = "No fault new since ao open is left in the file.";
export const NO_OVERFLOW = "No overflow, overlap or edge fault new since ao open is left in the file";
