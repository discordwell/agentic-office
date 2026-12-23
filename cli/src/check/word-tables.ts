// The tables of a Word file whose columns are set wrong: a word its column is too narrow for, which Word breaks inside
// the word, "Ap" over "r", and a table that runs off its page. Both are found as a save finds them (narrow-columns.ts,
// wide-tables.ts); here each table is named by its first row's words.
import { cut, tableNames, type Finding } from "@agentic-office/service/ao/check";
import type { BrokenTable, TableFit, WideTable } from "@agentic-office/service/core";
import { brokenSeen, madeBroken } from "../narrow-columns.ts";
import { FAR, madeWide, wideIn, wideSeen } from "../wide-tables.ts";
import type { WordLook } from "./parts.ts";

const pt = (points: number): string => `${Math.round(points)} pt`;
const set = (widths: readonly number[]): string => `Set its columns to ${widths.map((w) => Math.round(w)).join(", ")} pt`;

function brokenFix(t: BrokenTable): string {
  if (t.widths !== null) return `${set(t.widths)}, which keeps every word whole`;
  return `Its longest words need ${pt(t.needs)} side by side and the page's text is ${pt(t.text)}: turn its page to landscape, or set its words smaller`;
}

function wideFix({ fit, turned, width, columns }: WideTable): string {
  if (columns) return `${fit.whole ? `${set(fit.widths)}, which fits the column, or give` : "Give"} it a section of its own in one column`;
  if (fit.whole) return `${set(fit.widths)}, which fits the page`;
  const smaller = "and its words smaller, to fit the page";
  if (turned === null) return `${set(fit.widths)}, ${smaller}`;
  if (width <= turned.room) return "Turn its page to landscape";
  return `Turn its page to landscape and ${set(turned.widths).replace(/^S/u, "s")}${turned.whole ? "" : `, ${smaller}`}`;
}

const brokenIn = (t: BrokenTable, column: number): number => t.words.filter((w) => w.column === column).length;
/** The words of a table that no column broke before: one that broke as many others at the same width was too narrow already. */
function newlyBroken(t: BrokenTable, now: readonly BrokenTable[], was: readonly BrokenTable[]): BrokenTable[] {
  const whole = now.find((x) => x.at === t.at) ?? t;
  const alike = was.filter((o) => o.columns.length === t.columns.length);
  const had = (c: number): boolean => alike.some((o) => Math.abs((o.columns[c - 1] ?? 0) - (t.columns[c - 1] ?? 0)) < 1 && brokenIn(o, c) >= brokenIn(whole, c));
  const words = t.words.filter((w) => !had(w.column));
  return words.length === 0 ? [] : [{ ...t, words }];
}

export function tableFindings(at: WordLook): Finding[] {
  const now = wideIn(at.bytes.now);
  // One that only stands out past the margin may be as its author set it, where no old file tells.
  const wide = now.wide.filter((t) => t.lost > 0 || (at.was !== null && t.past >= FAR));
  if (wide.length === 0 && now.broken.length === 0) return [];
  const was = wideIn(at.bytes.was);
  const names = tableNames(at.now);
  const named = (k: number): string => ((names[k] ?? "") === "" ? `table ${k + 1}` : `the table "${cut(names[k] ?? "", 48)}"`);
  const made = madeWide(wide, was.wide);
  return [
    ...wide
      .filter((t) => made.has(t))
      .map((t): Finding => ({ key: `wide ${named(t.at)}`, at: named(t.at), seen: `it ${wideSeen(t)}`, fix: wideFix(t), rank: t.lost > 0 ? 1 : 2 })),
    ...madeBroken({ ...now, wide }, () => was).flatMap((t) => newlyBroken(t, now.broken, was.broken)).map((t): Finding => ({ key: `broken ${named(t.at)}`, at: named(t.at), seen: `its ${brokenSeen(t)}`, fix: brokenFix(t), rank: 2 })),
  ];
}
