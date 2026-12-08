// A sheet's `# filter buttons on A1:F80` line: the one fact line a save writes. A new range moves the sheet's filter
// buttons there, as a rule's line in format.md moves its rule; a save makes no filter where the sheet has none.
import { parseA1 } from "@agentic-office/types";
import { problem, type Ctx } from "./diff-ctx.ts";
import type { Parsed } from "./parse.ts";

const FILTER_LINE = /^# filter buttons on (\S+)$/u;

/** A fact line read as the filter's line: its move as an edit, or a problem; false for any other line. */
export function onFilterLine(c: Ctx, p: Extract<Parsed, { readonly kind: "fact" }>): boolean {
  const m = FILTER_LINE.exec(p.text.trim());
  if (m === null) return false;
  const base = c.base.text
    .split("\n")
    .map((l) => FILTER_LINE.exec(l))
    .find((x): x is RegExpExecArray => x !== null);
  const was = base === undefined ? null : parseA1(base[1] ?? "");
  if (base === undefined || was === null || !was.ok) {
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
    problem(c, p, p.text, `write the range the buttons cover, its header row first, as ${base[1]}`);
    return true;
  }
  const [a, b] = [was.range, to.range];
  if (a.top === b.top && a.left === b.left && a.bottom === b.bottom && a.right === b.right)
    return true;
  c.edits.push({
    kind: "rule",
    sheet: c.sheet,
    rule: { kind: "filter", from: [a], to: [b] },
    from: { file: c.path, lines: [p.line], before: base[0], after: p.text.trim() },
  });
  return true;
}
