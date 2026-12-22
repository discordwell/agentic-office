// A sheet's `# filter buttons on A1:F80` line. A new range moves the sheet's filter buttons there, as a rule's line in
// format.md moves its rule, one typed where the sheet has none puts them on, and the line taken out takes them off.
import { formatA1, parseA1, type Area } from "@agentic-office/types";
import { problem, type Ctx } from "./diff-ctx.ts";
import type { From, SheetEdit } from "./edits.ts";
import type { Parsed } from "./parse.ts";

const FILTER_LINE = /^# filter buttons on (\S+)$/u;
/** The line as it is typed another way: `filter A1:F80`, `add filter to A1:F80`. */
const ASK = /^#?\s*(?:(?:add|put|turn on|set) )?(?:an? )?(?:auto ?)?filters?(?: buttons?)?(?: (?:on|to|over|in|for))?:? (\$?[A-Z]{1,3}\$?\d\S*)$/iu;
/** The word a look's line has for one. */
export const FILTER_WORD: RegExp = /^(?:auto ?)?filter(?:s|ed| buttons)?$/iu;
/** Whether a line asks for filter buttons, in whichever file it is typed. */
export const isFilterAsk = (line: string): boolean => ASK.test(line.trim());

/** The filter's line of the layout; null for a sheet with no filter buttons. */
function baseLine(c: Ctx): { readonly text: string; readonly line: number; readonly on: string } | null {
  for (const [k, text] of c.base.text.split("\n").entries()) {
    const on = FILTER_LINE.exec(text)?.[1];
    if (on !== undefined) return { text, line: k + 1, on };
  }
  return null;
}

const facts = (lines: readonly string[]): string[] => lines.map((l) => l.trim()).filter((l) => /^# /u.test(l));

/**
 * The filter's line taken out of the file, which takes the buttons off. A file that has lost other `#` lines with it may
 * be one written anew without them, which says nothing of the filter: they stay.
 */
export function onFilterGone(c: Ctx, lines: readonly string[]): void {
  const was = baseLine(c);
  if (was === null) return;
  const now = new Set(facts(lines));
  if ([...now].some((l) => /^# filter buttons\b/u.test(l))) return;
  const others = facts(c.base.text.split("\n")).filter((l) => l !== was.text);
  if (others.some((l) => !now.has(l))) {
    if (others[0] !== undefined && now.has(others[0]))
      c.notes.push(
        `${c.path}: the filter buttons on ${was.on} stay, as other \`#\` lines are gone with theirs: to take them off, take out \`${was.text}\` alone`,
      );
    return;
  }
  const at = parseA1(was.on);
  if (!at.ok) return;
  c.edits.push({
    kind: "rule",
    sheet: c.sheet,
    rule: { kind: "filter", from: [at.range], to: [] },
    from: { file: c.path, lines: [was.line], before: was.text, after: "", gone: true },
  });
}

/** The filter's buttons asked on a range, where the sheet has them already moved there. */
export const filterEdit = (sheet: string, on: Area, from: From): SheetEdit => ({
  kind: "rule",
  sheet,
  rule: { kind: "filter", from: [], to: [on] },
  from,
});

/** A line read as the filter's: its buttons as an edit, or a problem; false for any other line. */
export function onFilterLine(c: Ctx, p: Extract<Parsed, { readonly kind: "fact" | "unknown" }>): boolean {
  const m = ASK.exec(p.text.trim());
  if (m === null) return false;
  const base = baseLine(c);
  const was = base === null ? null : parseA1(base.on);
  const to = parseA1((m[1] ?? "").replaceAll("$", "").toUpperCase());
  if (!to.ok || to.sheet !== null) {
    problem(c, p, p.text, `write the range the buttons cover, its header row first, as ${base?.on ?? "`# filter buttons on A1:F80`"}`);
    return true;
  }
  if (was?.ok === true && formatA1(was.range, null) === formatA1(to.range, null)) return true;
  c.edits.push(filterEdit(c.sheet, to.range, { file: c.path, lines: [p.line], before: base?.text ?? "", after: p.text.trim() }));
  return true;
}
