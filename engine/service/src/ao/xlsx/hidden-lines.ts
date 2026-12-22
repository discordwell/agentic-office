// A sheet's hidden rows and columns in its file: the `# hidden rows: 5, 7 to 9` line, whose lines a save hides, showing
// again those it names no more, and `hide columns C to E` or `unhide row 5` typed on a line of its own.
import { problem, type Ctx } from "./diff-ctx.ts";
import type { From, SheetEdit } from "./edits.ts";
import { linesIn, runsOf, spanName, spansOf, type Axis, type Span } from "./line-spans.ts";
import type { Parsed } from "./parse.ts";

const FACT = /^#\s*hidden (rows|col(?:umn)?s):\s*(.*)$/iu;
const ASK = /^(hide|hidden|unhide|show) (rows?|col(?:umn)?s?):? (.+)$/iu;
const FORMS = "`hide rows 5 to 9`, `hide column C`, `unhide rows 5 to 9`";

const axisOf = (word: string): Axis => (/^row/iu.test(word) ? "rows" : "cols");
/** Whether a line is the axis' own `# hidden …` line. */
const factOf = (text: string, axis: Axis): boolean => {
  const m = FACT.exec(text);
  return m !== null && axisOf(m[1] ?? "") === axis;
};
const kindWord = (axis: Axis, spans: readonly Span[]): string => {
  const one = spans.length === 1 && spans[0]?.first === spans[0]?.last;
  return `${axis === "rows" ? "row" : "column"}${one ? "" : "s"}`;
};

/** The edit that hides whole lines, or shows them again. */
export const hiddenEdit = (sheet: string, axis: Axis, spans: readonly Span[], hidden: boolean, from: Omit<From, "after">): SheetEdit => ({
  kind: "lines",
  sheet,
  axis,
  spans,
  set: { hidden },
  from: { ...from, after: `${kindWord(axis, spans)} ${spans.map((s) => spanName(axis, s)).join(", ")} ${hidden ? "hidden" : "shown again"}` },
});

/** The layout's line of the axis' hidden lines. */
function baseFact(c: Ctx, axis: Axis): { readonly text: string; readonly line: number; readonly spans: readonly Span[] | null } | null {
  for (const [k, text] of c.base.text.split("\n").entries()) {
    const m = FACT.exec(text);
    if (m !== null && axisOf(m[1] ?? "") === axis) return { text, line: k + 1, spans: spansOf(axis, m[2] ?? "") };
  }
  return null;
}

/** The edits that take the hidden lines from `was` to `now`. */
function between(c: Ctx, axis: Axis, [was, now]: readonly [readonly number[], readonly number[]], from: Omit<From, "after">): void {
  const more = runsOf(now.filter((n) => !was.includes(n)));
  const less = runsOf(was.filter((n) => !now.includes(n)));
  if (more.length > 0) c.edits.push(hiddenEdit(c.sheet, axis, more, true, from));
  if (less.length > 0) c.edits.push(hiddenEdit(c.sheet, axis, less, false, from));
}

/** A line read as one that hides or shows rows or columns: its edits, or why it is none; false for any other line. */
export function onHiddenLine(c: Ctx, p: Extract<Parsed, { readonly kind: "fact" | "unknown" }>): boolean {
  const text = p.text.trim();
  const from = { file: c.path, lines: [p.line], before: "" };
  const fact = FACT.exec(text);
  if (fact !== null) {
    const axis = axisOf(fact[1] ?? "");
    const base = baseFact(c, axis);
    if (base?.text.trim() === text) return true;
    const spans = spansOf(axis, fact[2] ?? "");
    if (spans === null || base?.spans === null) problem(c, p, p.text, `name the lines to hide or to show by a line of its own: ${FORMS}`);
    else between(c, axis, [linesIn(base?.spans ?? []), linesIn(spans)], { ...from, before: base?.text ?? "" });
    return true;
  }
  const ask = ASK.exec(text.replace(/^#\s*/u, ""));
  if (ask === null) return false;
  const axis = axisOf(ask[2] ?? "");
  const spans = spansOf(axis, ask[3] ?? "");
  if (spans === null) problem(c, p, p.text, `it names no ${axis === "rows" ? "row by its number" : "column by its letter"}: write ${FORMS}`);
  else c.edits.push(hiddenEdit(c.sheet, axis, spans, /^hid/iu.test(ask[1] ?? ""), from));
  return true;
}

const facts = (lines: readonly string[]): string[] => lines.map((l) => l.trim()).filter((l) => /^# /u.test(l));

/**
 * The hidden lines' own line taken out of the file, which shows them again. A file that has lost other `#` lines with it
 * may be one written anew without them, which says nothing of what is hidden: it stays hidden.
 */
export function onHiddenGone(c: Ctx, lines: readonly string[]): void {
  const now = facts(lines);
  for (const axis of ["rows", "cols"] as const) {
    const was = baseFact(c, axis);
    if (was?.spans == null || now.some((l) => factOf(l, axis))) continue;
    const others = facts(c.base.text.split("\n")).filter((l) => !FACT.test(l));
    if (others.some((l) => !now.includes(l))) continue;
    c.edits.push(hiddenEdit(c.sheet, axis, was.spans, false, { file: c.path, lines: [was.line], before: was.text, gone: true }));
  }
}
