// A sheet's conditional formats and data validations as format.md lines: `conditional Q2:Q412: bold when Q2>0` and
// `validation B2:B40: takes one of: Yes, No`. A line is matched to its rule by its words: a new range moves the rule,
// more ranges on its line or on a second line with its words grow it, and its line removed removes it. A list's line
// with other choices on the list's cells gives it those choices (lists.ts). A list's line on cells no validation has
// makes a new list; a save makes no other new rule.
import { translateFormula } from "../../core/formula/index.ts";
import type { SheetModel, WorkbookModel } from "../../core/sml/index.ts";
import { formatA1, parseA1, type Area } from "@agentic-office/types";
import type { Problem, SheetEdit } from "./edits.ts";
import { listChoices, validationWords } from "./facts.ts";
import { listChange, newListOf, type ListOf } from "./lists.ts";

export type RuleKind = "conditional" | "validation";

export interface RuleLine {
  readonly sheet: string;
  readonly kind: RuleKind;
  readonly areas: readonly Area[];
  /** What the rule does, as its line says it after the colon. */
  readonly words: string;
  readonly line: number;
  /** A drop-down list's rule as the file holds it; undefined on a line as the agent wrote it. */
  readonly list?: ListOf;
}

const PATH = "format.md";
/** What a drop-down list's line says before its choices. */
const LIST = "takes one of: ";
const a1 = (a: Area): string => formatA1(a, null);
export const ruleText = (r: Omit<RuleLine, "line" | "sheet">): string =>
  `${r.kind} ${r.areas.map(a1).join(" ")}: ${r.words}`;

/** The cells a list's formula1 reads when it is a defined name, as the name holds them; else undefined. */
const namedCells = (model: WorkbookModel, formula: string): string | undefined =>
  model.names.find(
    (n) => n.builtin === null && n.name.toLowerCase() === formula.replace(/^=/u, "").toLowerCase(),
  )?.formula;

/** The sheet's rules as format.md shows them; x14 rules, which a save does not write, are left to the sheet's facts. */
export function sheetRules(model: WorkbookModel, sheet: SheetModel): Omit<RuleLine, "line">[] {
  const of = (kind: RuleKind, areas: readonly Area[], words: string | null) =>
    words === null ? [] : [{ sheet: sheet.name, kind, areas, words }];
  return [
    ...sheet.conditional
      .filter((c) => c.from === "main")
      .flatMap((c) => of("conditional", c.at, c.summary.trim() || "a rule of its own")),
    ...sheet.validations
      .filter((v) => v.from === "main")
      .flatMap((v) =>
        of("validation", v.at, validationWords(model, sheet, v)?.trim() ?? null).map((r) =>
          v.type !== "list"
            ? r
            : {
                ...r,
                list: {
                  formula: v.formula1.replace(/^=/u, ""),
                  typed: v.listValues !== null,
                  choices: listChoices(model, sheet, v),
                  named: namedCells(model, v.formula1),
                },
              },
        ),
      ),
  ];
}

/** A format.md line read as a rule line, or null when it is none. Its areas run to the first ": ". */
export function readRule(sheet: string, line: number, text: string): RuleLine | string | null {
  const m = /^(conditional|validation) /iu.exec(text.trim());
  if (m === null) return null;
  const rest = text.trim().slice(m[0].length);
  const colon = rest.indexOf(": ");
  if (colon < 0)
    return "a rule line is `conditional Q2:Q412: <its words>`, its words as the line showed them";
  const areas: Area[] = [];
  for (const ref of rest
    .slice(0, colon)
    .split(/[ ,]+/u)
    .filter((x) => x !== "")) {
    const p = parseA1(ref.replaceAll("$", ""));
    if (!p.ok || p.sheet !== null) return `${ref} is no range of this sheet: write it as Q2:Q412`;
    areas.push(p.range);
  }
  if (areas.length === 0)
    return "a rule line names its ranges before the colon: remove the line to remove the rule";
  const kind = (m[1] ?? "").toLowerCase() as RuleKind;
  const said = rest.slice(colon + 2).trim();
  // A list's cells alone, `(from D2:D9)`, say the list: the line reads as laid out, with what it is before them.
  const words = kind === "validation" && /^\(from [^()]+\)$/iu.test(said) ? `${LIST}${said}` : said;
  return { sheet, kind, areas, words, line };
}

const keyOf = (r: Pick<RuleLine, "sheet" | "kind" | "words">): string =>
  `${r.sheet}|${r.kind}|${r.words}`;
const same = (a: readonly Area[], b: readonly Area[]): boolean =>
  a.map(a1).join(" ") === b.map(a1).join(" ");
const meets = (a: readonly Area[], b: readonly Area[]): boolean =>
  a.some((x) =>
    b.some((y) => x.left <= y.right && y.left <= x.right && x.top <= y.bottom && y.top <= x.bottom),
  );

function moveEdit(
  base: RuleLine,
  to: readonly Area[],
  lines: readonly number[],
  list?: { readonly formula: string; readonly line: RuleLine },
): SheetEdit {
  return {
    kind: "rule",
    sheet: base.sheet,
    rule: {
      kind: base.kind,
      from: base.areas,
      to,
      ...(list === undefined ? {} : { list: list.formula }),
    },
    from: {
      file: PATH,
      lines: lines.length === 0 ? [base.line] : lines,
      before: ruleText(base),
      after:
        list !== undefined
          ? ruleText(list.line)
          : to.length === 0
            ? ""
            : ruleText({ ...base, areas: to }),
    },
  };
}

/**
 * A line on cells no rule of its kind has: a new drop-down list where it gives a list's choices, else a problem that
 * says what to write. A cell takes one validation, so a list's line on cells another one covers is refused.
 */
function newRule(r: RuleLine, base: readonly RuleLine[], edits: SheetEdit[]): string | null {
  const list = `\`validation ${r.areas.map(a1).join(" ")}: takes one of: Yes, No\``;
  const one = `no line makes a new rule but a drop-down list, ${list}, or \`takes one of: (from D2:D9)\` for choices in cells`;
  if (r.kind !== "validation")
    return `no ${r.kind} rule of ${r.sheet} reads "${r.words}", and a save makes no new ${r.kind} rule: to give these cells a rule the sheet has, add their range to that rule's line; ${one}`;
  const held = base.find((b) => b.sheet === r.sheet && b.kind === r.kind && meets(b.areas, r.areas));
  if (held !== undefined)
    return `${held.areas.map(a1).join(" ")} has a validation already, \`${ruleText(held)}\`, and a cell takes one: change that rule's line, or name cells no rule covers`;
  const twin = edits.some(
    (e) => e.kind === "rule" && e.sheet === r.sheet && e.rule.from.length === 0 && meets(e.rule.to, r.areas),
  );
  if (twin) return "another new list of this save takes some of these cells, and a cell takes one list";
  const change = newListOf(r.words);
  if (change === null) return `no validation rule of ${r.sheet} reads "${r.words}": ${one}`;
  if (change.kind !== "write") return change.kind === "refused" ? change.why : null;
  edits.push({
    kind: "rule",
    sheet: r.sheet,
    rule: { kind: "validation", from: [], to: r.areas, list: change.formula },
    from: { file: PATH, lines: [r.line], before: "", after: ruleText(r) },
  });
  return null;
}

/** What a rule whose test names its first cell's own column or row asks of a cell of another column; "" for any other. */
function ownTest(b: RuleLine): string {
  const test = /^.*\bwhen (.+)$/u.exec(b.words)?.[1];
  const a = b.areas[0];
  if (test === undefined || a === undefined) return "";
  const beside = { row: a.top, col: a.right + 1 };
  const moved = translateFormula(test, { row: a.top, col: a.left }, beside)?.text;
  if (moved === undefined || moved === test) return "";
  const at = a1({ top: beside.row, bottom: beside.row, left: beside.col, right: beside.col });
  return `, each new cell tested by its own cells, ${at} by ${moved} and not by ${test}`;
}

/** A stray line read as rule `b` with its words changed: a list's new choices, else a problem that says what to do. */
function rewordedEdit(r: RuleLine, b: RuleLine, edits: SheetEdit[]): string | null {
  const change = b.list === undefined ? null : listChange(b.list, r.words);
  if (change?.kind === "write")
    edits.push(moveEdit(b, r.areas, [r.line], { formula: change.formula, line: r }));
  else if (change?.kind === "same" && !same(r.areas, b.areas))
    edits.push(moveEdit(b, r.areas, [r.line]));
  if (change !== null && change.kind !== "refused") return null;
  const back = `write the line back as \`${ruleText(b)}\`, with other ranges if you want${ownTest(b)}`;
  return change?.kind === "refused"
    ? change.why
    : b.list === undefined
      ? `a save moves, grows and removes a rule, and no line changes what it does: ${back}`
      : `a save moves, grows and removes a rule and changes a list's choices after \`takes one of:\` or in its \`(from …)\`, and no line changes what else it does: ${back}`;
}

/**
 * Rules with the same words: each keeps the line naming its own cells. A line naming cells none of them has is one
 * of them moved, so a rule that lost its line takes it; a rule left with no line goes; a line more than the rules
 * there are grows the first rule that stays.
 */
function twinEdits(twins: readonly RuleLine[], lines: readonly RuleLine[], edits: SheetEdit[]): void {
  const lost = twins.filter((b) => !lines.some((l) => same(l.areas, b.areas)));
  const free = lines.filter((l) => !twins.some((b) => same(l.areas, b.areas)));
  const more = free.slice(lost.length);
  const grown = twins.find((b) => !lost.slice(free.length).includes(b));
  for (const b of twins) {
    const at = lost.indexOf(b);
    const own = at < 0 ? undefined : free[at];
    if (at >= 0 && own === undefined) edits.push(moveEdit(b, [], []));
    else if (own !== undefined || (b === grown && more.length > 0)) {
      const taken = [...(own === undefined ? [] : [own]), ...(b === grown ? more : [])];
      const to = [...(own === undefined ? b.areas : []), ...taken.flatMap((l) => l.areas)];
      edits.push(
        moveEdit(
          b,
          to,
          taken.map((l) => l.line),
        ),
      );
    }
  }
}

/**
 * The rules with the same words (`rules`) that lost their lines to a stray line on their cells: the stray is that rule
 * with its words changed. A rule may be one only while no line with the old words is left for it, as that line is the
 * rule moved.
 */
function rewordedOf(
  rules: readonly RuleLine[],
  lines: readonly RuleLine[],
  strays: readonly RuleLine[],
  reworded: Map<RuleLine, RuleLine>,
): Set<RuleLine> {
  const lost = rules.filter((b) => !lines.some((l) => same(l.areas, b.areas)));
  const free = lines.filter((l) => !rules.some((b) => same(l.areas, b.areas)));
  const out = new Set<RuleLine>();
  for (const b of lost) {
    if (out.size >= lost.length - free.length) break;
    const mine = strays.filter(
      (s) => s.sheet === b.sheet && s.kind === b.kind && meets(s.areas, b.areas) && !reworded.has(s),
    );
    const stray = mine.find((s) => same(s.areas, b.areas)) ?? mine[0];
    if (stray === undefined) continue;
    reworded.set(stray, b);
    out.add(b);
  }
  return out;
}

/** One rule's lines as a move to the cells they name together, or its removal when it has none. */
function movedEdit(b: RuleLine, lines: readonly RuleLine[], edits: SheetEdit[]): void {
  const to = lines
    .flatMap((l) => l.areas)
    .filter((a, i, all) => all.findIndex((x) => same([x], [a])) === i);
  if (!same(to, b.areas))
    edits.push(
      moveEdit(
        b,
        to,
        lines.map((l) => l.line),
      ),
    );
}

/** The lines by what they say and where: rules with the same words on one sheet together, in their order. */
function byKey(rules: readonly RuleLine[]): Map<string, RuleLine[]> {
  const out = new Map<string, RuleLine[]>();
  for (const r of rules) out.set(keyOf(r), [...(out.get(keyOf(r)) ?? []), r]);
  return out;
}

/**
 * Each rule whose lines now cover other cells, as a move to the cells they name together; one whose words no line
 * holds is removed; a list's line with other choices on the list's cells gives it those, and leaves another list with
 * the same choices as it is. A list's line whose words no rule of the sheet has makes a new list; any other such line
 * is a problem: a save makes no other new rule.
 */
export function ruleEdits(
  base: readonly RuleLine[],
  now: readonly RuleLine[],
  edits: SheetEdit[],
  problems: Problem[],
): void {
  const byWords = byKey(now);
  const groups = byKey(base);
  const strays = now.filter((r) => !groups.has(keyOf(r)));
  const reworded = new Map<RuleLine, RuleLine>();
  for (const [key, rules] of groups) {
    const lines = byWords.get(key) ?? [];
    const taken = rewordedOf(rules, lines, strays, reworded);
    const rest = rules.filter((b) => !taken.has(b));
    const only = rules.length === 1 ? rest[0] : undefined;
    if (only !== undefined) movedEdit(only, lines, edits);
    else twinEdits(rest, lines, edits);
  }
  for (const r of strays) {
    const b = reworded.get(r);
    const why = b === undefined ? newRule(r, base, edits) : rewordedEdit(r, b, edits);
    if (why !== null) problems.push({ file: PATH, line: r.line, text: ruleText(r), why });
  }
}
