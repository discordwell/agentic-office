// What the receipt says of a typed number the saved cell does not show as it was typed: a sign the cell's own number
// format leaves out or shows another for, £20 in a column of dollars, and text that may mean a number, 1 200 or
// €1.200, which is stored as text and which a sum leaves out. And of a day before the first one a workbook
// holds, which is stored as the words typed, as Excel stores it.
import { columnLetters } from "@agentic-office/types";
import type { SheetModel, WorkbookModel } from "../../core/sml/index.ts";
import type { SheetEdit } from "./edits.ts";
import { moneyMeant } from "./money.ts";
import { beforeDays, shownText, valueText } from "./text.ts";
import { numberMeant } from "./typed-number.ts";
import { writtenCells, type WrittenCell } from "./written-cells.ts";

/** Cells named one by one; past this many the rest are counted. */
const NAMED = 4;

/** What stands beside the digits of a shown number: "£" in "-£1,200.50", "%" in "5%". */
const mark = (shown: string): string => shown.replace(/[\d\s.,()+-]/gu, "");

const place = (s: SheetModel, w: WrittenCell): string => `${s.name}!${columnLetters(w.col)}${w.row}`;

const rest = (n: number): string => (n > NAMED ? ` and ${n - NAMED} more` : "");

/** The cells whose own format shows another sign than the one typed, one line a format and form typed. */
function signsKept(after: WorkbookModel, s: SheetModel, cells: readonly WrittenCell[]): string[] {
  const by = new Map<string, { readonly at: string[]; readonly line: (at: string) => string }>();
  for (const w of cells) {
    const v = w.value;
    const c = s.cells.get(w.row, w.col);
    if (v === null || typeof v !== "object" || !("number" in v) || c?.input.kind !== "number") continue;
    const code = after.styles.xf(c.xf)?.code ?? "General";
    const [was, now] = [
      valueText({ kind: "number", n: v.number }, v.format, after.date1904),
      shownText(c, after),
    ];
    if (mark(was) === mark(now)) continue;
    const key = `${v.format}\n${code}`;
    const at = place(s, w);
    const line = (all: string): string =>
      `${all}: typed ${was}, shows ${now}, as its own number format ${code} stands; to show it as typed, write in format.md \`${at.slice(s.name.length + 1)}: number ${v.format}\``;
    const had = by.get(key);
    if (had === undefined) by.set(key, { at: [at], line });
    else had.at.push(at);
  }
  return [...by.values()].map((x) => x.line(`${x.at.slice(0, NAMED).join(", ")}${rest(x.at.length)}`));
}

/** The cells whose typed text may mean a number, each with how that number is written. */
function numbersAsText(s: SheetModel, cells: readonly WrittenCell[]): string[] {
  const all = cells.flatMap((w) => {
    if (typeof w.value !== "string" || s.cells.get(w.row, w.col)?.input.kind !== "text") return [];
    const meant = numberMeant(w.value.trim()) ?? moneyMeant(w.value.trim());
    return meant === null ? [] : [`${place(s, w)} ${w.value.trim()} (as a number: ${meant})`];
  });
  return all.length === 0
    ? []
    : [`stored as text, so a sum leaves it out: ${all.slice(0, NAMED).join(", ")}${rest(all.length)}`];
}

/** The cells whose typed day is before the first one a workbook holds, with what its words do to a sum and a sort. */
function daysAsWords(s: SheetModel, cells: readonly WrittenCell[]): string[] {
  const all = cells.flatMap((w) =>
    typeof w.value === "string" && beforeDays(w.value) ? [`${place(s, w)} ${w.value.trim()}`] : [],
  );
  return all.length === 0
    ? []
    : [
        `stored as words, as a workbook's days begin on 1900-01-01, so a formula counts no days from them, a sum leaves them out, and a sort puts them after every date: ${all.slice(0, NAMED).join(", ")}${rest(all.length)}`,
      ];
}

/** The receipt's lines for the typed numbers of a save's `written` edits; `named` gives each sheet's name in `after`. */
export function typedSaid(
  after: WorkbookModel,
  written: readonly SheetEdit[],
  named: (sheet: string) => string,
): string[] {
  return after.sheets.flatMap((s) => {
    const cells = writtenCells(written.filter((e) => "sheet" in e && named(e.sheet) === s.name));
    return [...signsKept(after, s, cells), ...numbersAsText(s, cells), ...daysAsWords(s, cells)];
  });
}
