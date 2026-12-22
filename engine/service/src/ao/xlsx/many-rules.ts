// The format.md line that stands for many conditional formats of one pattern (rule-groups.ts), laid out and read back.
import type { Problem } from "./edits.ts";
import { manyText } from "./rule-groups.ts";
import { ruleText, type RuleLine } from "./rules.ts";

/** Such a line as format.md holds it now. */
export interface ManyLine {
  readonly sheet: string;
  readonly line: number;
  readonly text: string;
}
/** Such a line as laid out, with its rules. */
export interface ManyRules extends ManyLine {
  readonly rules: readonly RuleLine[];
}

/** The line, and under it what a changed one does. */
export function manyLines(rules: readonly Omit<RuleLine, "line">[]): string[] {
  const first = rules[0];
  return [
    `conditional ${manyText(rules)}`,
    `# without that line its ${rules.length} rules go, but for those written on lines of their own in its place, as \`${first === undefined ? "" : ruleText(first)}\``,
  ];
}

/**
 * The rules the file's lines of many stand for. A changed one is a problem, and its rules stay as they are: it is the
 * laid-out line of its sheet that the file lacks, the one with its words where there is one.
 */
export function rulesOf(
  base: readonly ManyRules[],
  now: readonly ManyLine[],
  problems: Problem[],
): RuleLine[] {
  const is = (a: ManyLine) => (b: ManyLine): boolean => a.sheet === b.sheet && a.text === b.text;
  const lost = base.filter((b) => !now.some(is(b)));
  return now.flatMap((l) => {
    const as = base.find(is(l));
    if (as !== undefined) return as.rules.map((r) => ({ ...r, line: l.line }));
    const near = lost.filter((b) => b.sheet === l.sheet);
    const words = l.text.slice(l.text.indexOf(": "));
    const was = near.find((b) => b.text.endsWith(words)) ?? near[0];
    const why =
      was === undefined
        ? "no such line is laid out for this sheet, and a save makes no new conditional rule"
        : `it stands for ${was.rules.length} rules, and no change of it is written: write it back as \`${was.text}\`, or in its place a line for each rule to keep, as \`${was.rules[0] === undefined ? "" : ruleText(was.rules[0])}\``;
    problems.push({ file: "format.md", line: l.line, text: l.text, why });
    return was?.rules ?? [];
  });
}
