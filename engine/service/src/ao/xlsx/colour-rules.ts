// The colour rules format.md's `conditional` lines make: a line with words no rule of its sheet has is a new rule, or,
// on a line of a standing rule whose own words are gone, that rule with other words. A line's place among the sheet's
// is its order: above a standing rule's line it goes before that rule, as Excel's list of rules reads.
import type { NewRule } from "@agentic-office/types";
import { apart as wordsApart } from "./takes-words.ts";
import { translateFormula } from "../../core/formula/index.ts";
import type { SheetEdit } from "./edits.ts";
import { ruleOfWords, rulesIn } from "./rule-words.ts";
import { ruleText, sameAreas, type RuleLine } from "./rules.ts";

type RuleEdit = Extract<SheetEdit, { kind: "rule" }>;

/** What the lines are read against: the sheet's standing rules, every line now, and the workbook's defined names. */
export interface Standing {
  readonly base: readonly RuleLine[];
  readonly now: readonly RuleLine[];
  /** The rule each line stands for: its words' own, or the one whose words it changes. */
  readonly ruleOf: (line: RuleLine) => RuleLine | undefined;
  /** Lower-case. */
  readonly names: ReadonlySet<string>;
}

/** The looks the workbook's rules have, by the words before `when`, those of the line's own sheet first. */
function looksOf(base: readonly RuleLine[], sheet: string): Map<string, number> {
  const out = new Map<string, number>();
  const own = [...base.filter((b) => b.sheet === sheet), ...base.filter((b) => b.sheet !== sheet)];
  for (const b of own)
    rulesIn(b.words).forEach((part, k) => {
      const look = /^(.+?) when /u.exec(part)?.[1]?.toLowerCase();
      const dxf = b.dxfs?.[k];
      if (look !== undefined && dxf != null && !out.has(look)) out.set(look, dxf);
    });
  return out;
}

/** The priority of the first standing rule whose line stands below `r` on its sheet; undefined where none does. */
function firstBelow(r: RuleLine, s: Standing): number | undefined {
  const below = s.now
    .filter((l) => l.sheet === r.sheet && l.kind === "conditional" && l.line > r.line)
    .flatMap((l) => s.ruleOf(l) ?? []);
  return below[0]?.priority;
}

/** A new colour rule's edit, or why its words make none. */
export function newColour(r: RuleLine, s: Standing): RuleEdit | string {
  const looks = looksOf(s.base, r.sheet);
  const make: NewRule[] = [];
  for (const part of rulesIn(r.words)) {
    const read = ruleOfWords(part, s.names, looks);
    if ("why" in read) return read.why;
    make.push(read.rule);
  }
  const first = firstBelow(r, s);
  return {
    kind: "rule",
    sheet: r.sheet,
    rule: { kind: "conditional", from: [], to: r.areas, make, ...(first === undefined ? {} : { first }) },
    from: { file: "format.md", lines: [r.line], before: "", after: ruleText(r) },
  };
}

/** A standing rule given the words of line `r`, at its own place and priority; or why its words make none. */
export function rewordedColour(r: RuleLine, b: RuleLine, s: Standing): RuleEdit | string {
  const [was, now] = [rulesIn(b.words), rulesIn(r.words)];
  const back = `, or write the line back as \`${ruleText(b)}\``;
  if (was.length !== now.length)
    return `the line holds ${was.length} rules, parted by ";": change the words of each, and give a further rule a line of its own${back}`;
  const looks = looksOf(s.base, r.sheet);
  const make: (NewRule | null)[] = [];
  for (const [k, part] of now.entries()) {
    const read = part === was[k] ? null : ruleOfWords(part, s.names, looks, b.dxfs?.[k] ?? undefined);
    if (read !== null && "why" in read) return `${read.why}${back}`;
    make.push(read === null ? null : read.rule);
  }
  return {
    kind: "rule",
    sheet: r.sheet,
    rule: { kind: "conditional", from: b.areas, ...(b.nth === undefined ? {} : { nth: b.nth }), to: r.areas, make },
    from: { file: "format.md", lines: [r.line], before: ruleText(b), after: ruleText(r) },
  };
}

/** The formulas that the words of a validation hold, each with no = before it: a bound's, or one of its own. */
const formulasIn = (words: string): string[] => {
  const { takes } = wordsApart(words);
  const own = /^takes what =(.+?)(?: allows)?$/su.exec(takes)?.[1];
  return own !== undefined ? [own] : takes.startsWith("takes one of") ? [] : [...takes.matchAll(/(?:^| )=(.+?)(?= and =|$)/gsu)].map((m) => m[1] ?? "");
};

/**
 * Whether line `l`, in the words of standing rule `b`, asks another thing of its cells than `b` grown over them would:
 * `when B2<TODAY()` on column A tests column B, where the rule of column B grown to A would test A.
 */
export function asksApart(b: RuleLine, l: RuleLine): boolean {
  const [from, to] = [b.areas[0], l.areas[0]];
  // A validation's formula is written for the first cell of its line.
  if (b.kind === "validation") {
    if (from === undefined || to === undefined || sameAreas(b.areas, l.areas)) return false;
    return formulasIn(b.words).some((f) => { const moved = translateFormula(f, { row: from.top, col: from.left }, { row: to.top, col: to.left }); return moved !== null && moved.text !== f; });
  }
  const test = /\bwhen (.+)$/u.exec(b.words)?.[1];
  if (b.kind !== "conditional" || from === undefined || to === undefined || test === undefined) return false;
  if (from.left === to.left || sameAreas(b.areas, l.areas)) return false;
  const moved = translateFormula(test, { row: from.top, col: from.left }, { row: from.top, col: to.left });
  return moved !== null && moved.text !== test;
}
