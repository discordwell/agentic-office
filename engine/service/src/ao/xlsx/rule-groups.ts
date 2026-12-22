// Conditional formats of one pattern as one line. A sheet that was generated, or whose rows were pasted one by one,
// holds a rule a cell, alike but for the cells and the numbers they name; a line each would fill the sheet's file and
// format.md with them. The line in format.md stands for every rule of it: as laid out it leaves them as they are, and
// without it each goes but those written on lines of their own.
import { formatA1, parseA1, type Area } from "@agentic-office/types";

/** Rules of one pattern shown a line each, and rules a save took out named one by one; more are one line. */
export const EACH = 12;
/** Ranges such a line names; past this many the rest are counted. */
const RANGES = 6;

interface Ruled {
  readonly areas: readonly Area[];
  readonly words: string;
}

/** Words with the cells and numbers in them left open, but a colour's and a quoted text's: what a pattern's share. */
const patternOf = (words: string): string =>
  words.replaceAll(/"[^"]*"|(?:\$?\b[A-Z]{1,3}\$?\d+|\b\d+(?:\.\d+)?)\b(?! (?:fill|font)\b)/gu, (x) =>
    x.startsWith('"') ? x : "#",
  );

/** The rules in order, a rule alone or, where one pattern has more than EACH, all of its rules where the first is. */
export function ruleGroups<T extends Ruled>(rules: readonly T[]): (readonly T[])[] {
  const by = Map.groupBy(rules, (r) => patternOf(r.words));
  const out: (readonly T[])[] = [];
  for (const r of rules) {
    const all = by.get(patternOf(r.words)) ?? [r];
    if (all.length <= EACH) out.push([r]);
    else if (all[0] === r) out.push(all);
  }
  return out;
}

/** Ranges of the same columns one under the other as one, C2, C3 and C4 as C2:C4. */
function stacked(areas: readonly Area[]): Area[] {
  const out: Area[] = [];
  for (const a of areas.toSorted((x, y) => x.left - y.left || x.right - y.right || x.top - y.top)) {
    const last = out.at(-1);
    if (last !== undefined && last.left === a.left && last.right === a.right && a.top <= last.bottom + 1)
      out[out.length - 1] = { ...last, bottom: Math.max(last.bottom, a.bottom) };
    else out.push(a);
  }
  return out;
}

function rangesText(areas: readonly Area[], sheet: string | null = null): string {
  const all = stacked(areas);
  const more = all.length > RANGES ? ` and ${all.length - RANGES} more` : "";
  return `${all.slice(0, RANGES).map((a) => formatA1(a, sheet)).join(" ")}${more}`;
}

/** "C2:C301, 300 rules of one pattern: FFF2CC fill when value > 2 on C2, … on C3 … FFF2CC fill when value > 301 on C301". */
export function manyText(rules: readonly Ruled[]): string {
  const [first, second, last] = [rules[0], rules[1], rules.at(-1)];
  const own = (r: Ruled | undefined): string => (r === undefined ? "" : `${r.words} on ${rangesText(r.areas)}`);
  const said = rules.every((r) => r.words === first?.words)
    ? (first?.words ?? "")
    : `${own(first)}, ${own(second)} … ${own(last)}`;
  return `${rangesText(rules.flatMap((r) => r.areas))}, ${rules.length} rules of one pattern: ${said}`;
}

/** Whether a format.md line stands for many rules, as laid out or changed. */
export const isMany = (text: string): boolean =>
  /^conditional .+, \d+ rules of one pattern\b/iu.test(text);

/** "Larder!C2:C301", for ranges as the receipt's notes name them, sheet by sheet. */
export function cellsOf(ranges: readonly string[]): string {
  const read = ranges.flatMap((x) => x.split(" ")).flatMap((x) => {
    const p = parseA1(x);
    return p.ok ? [p] : [];
  });
  return [...Map.groupBy(read, (p) => p.sheet)]
    .map(([sheet, ps]) => rangesText(ps.map((p) => p.range), sheet))
    .join(", ");
}
