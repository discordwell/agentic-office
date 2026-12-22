// A sheet's `# filter buttons on A1:F80` line: the one fact line a save writes. A new range moves the sheet's filter
// buttons there, as a rule's line in format.md moves its rule, and the line taken out takes them off; a save makes no
// filter where the sheet has none.
import { parseA1 } from "@agentic-office/types";
import { problem, type Ctx } from "./diff-ctx.ts";
import type { Parsed } from "./parse.ts";

const FILTER_LINE = /^# filter buttons on (\S+)$/u;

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

/** A fact line read as the filter's line: its move as an edit, or a problem; false for any other line. */
export function onFilterLine(c: Ctx, p: Extract<Parsed, { readonly kind: "fact" }>): boolean {
  const m = FILTER_LINE.exec(p.text.trim());
  if (m === null) return false;
  const base = baseLine(c);
  const was = base === null ? null : parseA1(base.on);
  if (base === null || was === null || !was.ok) {
    problem(
      c,
      p,
      p.text,
      "the sheet has no filter buttons, and a save makes none: `table` on a look line of format.md makes the range an Excel table, with its own",
    );
    return true;
  }
  const to = parseA1((m[1] ?? "").replaceAll("$", "").toUpperCase());
  if (!to.ok || to.sheet !== null) {
    problem(c, p, p.text, `write the range the buttons cover, its header row first, as ${base.on}`);
    return true;
  }
  const [a, b] = [was.range, to.range];
  if (a.top === b.top && a.left === b.left && a.bottom === b.bottom && a.right === b.right)
    return true;
  c.edits.push({
    kind: "rule",
    sheet: c.sheet,
    rule: { kind: "filter", from: [a], to: [b] },
    from: { file: c.path, lines: [p.line], before: base.text, after: p.text.trim() },
  });
  return true;
}
