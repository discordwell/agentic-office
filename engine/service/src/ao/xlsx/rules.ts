// A sheet's conditional formats and data validations as format.md lines: `conditional Q2:Q412: bold when Q2>0` and
// `validation B2:B40: takes one of: Yes, No`. A line is matched to its rule by its words: a new range moves the rule,
// more ranges on its line or on a second line with its words grow it, and its line removed removes it. A list's line
// with other choices on the list's cells gives it those choices (lists.ts). A list's line on cells no validation has
// makes a new list, and a colour rule's line with words of its own makes a new one (colour-rules.ts).
import { areasMeet, heldBy, type Held } from "../../core/sheet-ops/one-validation.ts";
import { withNth } from "../../core/sheet-ops/rule-nth.ts";
import type { SheetModel, WorkbookModel } from "../../core/sml/index.ts";
import { formatA1, parseA1, type Area } from "@agentic-office/types";
import type { Problem, SheetEdit } from "./edits.ts";
import { listChoices, validationWords } from "./facts.ts";
import { listChange, newListOf, type ListOf } from "./lists.ts";
import { asksApart, newColour, rewordedColour } from "./colour-rules.ts";
import { apart, messagesAsked, messagesProblem, takesOf } from "./takes-words.ts";

export type RuleKind = "conditional" | "validation";

export interface RuleLine {
  readonly sheet: string;
  readonly kind: RuleKind;
  readonly areas: readonly Area[];
  /** Which of the sheet's rules on those cells it is as the file holds them, from 0; undefined on a line as written. */
  readonly nth?: number;
  /** What the rule does, as its line says it after the colon. */
  readonly words: string;
  readonly line: number;
  /** A drop-down list's rule as the file holds it; undefined on a line as the agent wrote it. */
  readonly list?: ListOf;
  /** A conditional format as the file holds it: the first of its rules' priorities, and each one's look. */
  readonly priority?: number;
  readonly dxfs?: readonly (number | null)[];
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

/** The sheet's rules as format.md shows them, its colour rules in the order they apply; x14 rules, which a save does not write, are left to the sheet's facts. */
export function sheetRules(model: WorkbookModel, sheet: SheetModel): Omit<RuleLine, "line">[] {
  const of = (kind: RuleKind, areas: readonly Area[], nth: number, words: string | null) =>
    words === null ? [] : [{ sheet: sheet.name, kind, areas, nth, words }];
  return [
    ...withNth(sheet.conditional.filter((c) => c.from === "main"))
      .map(({ rule: c, nth }) => ({ c, nth, priority: Math.min(...c.rules.map((r) => r.priority)) }))
      .toSorted((a, b) => a.priority - b.priority)
      .flatMap(({ c, nth, priority }) =>
        of("conditional", c.at, nth, c.summary.trim() || "a rule of its own").map((r) => ({
          ...r,
          priority,
          dxfs: c.rules.map((x) => x.dxf),
        })),
      ),
    ...withNth(sheet.validations.filter((v) => v.from === "main"))
      .flatMap(({ rule: v, nth }) =>
        of("validation", v.at, nth, validationWords(model, sheet, v)?.trim() ?? null).map((r) =>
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
export const sameAreas = (a: readonly Area[], b: readonly Area[]): boolean =>
  a.map(a1).join(" ") === b.map(a1).join(" ");

/** What a line asks of a validation beside its cells: a list's choices, another thing to take, or words beside the cells. */
type Asks = Pick<Extract<SheetEdit, { kind: "rule" }>["rule"], "list" | "takes" | "says">;

function moveEdit(
  base: RuleLine,
  to: readonly Area[],
  lines: readonly number[],
  asks?: Asks & { readonly line: RuleLine },
): SheetEdit {
  return {
    kind: "rule",
    sheet: base.sheet,
    rule: {
      kind: base.kind,
      from: base.areas,
      ...(base.nth === undefined ? {} : { nth: base.nth }),
      to,
      ...(asks?.list === undefined ? {} : { list: asks.list }),
      ...(asks?.takes === undefined ? {} : { takes: asks.takes }),
      ...(asks?.says === undefined ? {} : { says: asks.says }),
    },
    from: {
      file: PATH,
      lines: lines.length === 0 ? [base.line] : lines,
      before: ruleText(base),
      after:
        asks !== undefined
          ? ruleText(asks.line)
          : to.length === 0
            ? ""
            : ruleText({ ...base, areas: to }),
    },
  };
}

const heldWhy = (areas: readonly Area[], text: string): string =>
  `${areas.map(a1).join(" ")} has a validation already, \`${text}\`, and a cell takes one: change that rule's line, or name cells no rule covers`;

const NONE = { hint: null, error: null };
/** What no list says that its cells take, and how a line says it. */
const LIMITS = "`takes a whole number between 1 and 9`, `takes a number at least 0.5`, `takes a date between 2027-01-01 and 2027-12-31`, `takes a time at most 17:30`, `takes a text whose length is at most 20` or `takes what =COUNTIF(B:B,B2)=1 allows`";

/**
 * A line on cells no rule of its kind has: a new validation where its words say what the cells take, else a problem that
 * says what to write.
 */
function newRule(r: RuleLine, base: readonly RuleLine[], edits: SheetEdit[], date1904: boolean): string | null {
  const list = `\`validation ${r.areas.map(a1).join(" ")}: takes one of: Yes, No\``;
  const held = base.find((b) => b.sheet === r.sheet && b.kind === r.kind && areasMeet(b.areas, r.areas));
  const own = apart(r.words);
  const says = messagesAsked(NONE, own);
  const change = newListOf(own.takes);
  const takes = change === null ? takesOf(own.takes, date1904) : null;
  const isNew = change?.kind === "write" || (takes !== null && !("why" in takes));
  if (!isNew && held !== undefined) return heldWhy(held.areas, ruleText(held));
  if (change === null && takes === null) return `no validation rule of ${r.sheet} reads "${r.words}": a new one is a drop-down list, ${list}, or \`takes one of: (from D2:D9)\` for choices in cells, or a limit, ${LIMITS}`;
  if (change?.kind === "refused") return change.why;
  if (takes !== null && "why" in takes) return takes.why;
  const long = messagesProblem(says);
  if (long !== null) return long;
  const asks: Asks = { ...(change?.kind === "write" ? { list: change.formula } : {}), ...(takes === null ? {} : { takes }), ...(says === undefined ? {} : { says }) };
  if (asks.list === undefined && asks.takes === undefined) return null;
  edits.push({
    kind: "rule",
    sheet: r.sheet,
    rule: { kind: "validation", from: [], to: r.areas, ...asks },
    from: { file: PATH, lines: [r.line], before: "", after: ruleText(r) },
  });
  return null;
}

type RuleEdit = Extract<SheetEdit, { kind: "rule" }>;
interface Standing extends Held {
  readonly sheet: string;
  readonly text: string;
  readonly edit: RuleEdit | null;
}

/** The validations of the workbook as `edits` leave them, the new lists last. */
function standing(base: readonly RuleLine[], edits: readonly SheetEdit[]): Standing[] {
  const mine = edits.flatMap((e) => (e.kind === "rule" && e.rule.kind === "validation" ? [e] : []));
  const of = (b: RuleLine): RuleEdit | undefined =>
    mine.find((e) => e.sheet === b.sheet && (e.rule.nth ?? 0) === (b.nth ?? 0) && sameAreas(e.rule.from, b.areas));
  return [
    ...base.flatMap((b): Standing[] => {
      if (b.kind !== "validation") return [];
      const edit = of(b) ?? null;
      return [{ sheet: b.sheet, was: b.areas, to: edit?.rule.to ?? b.areas, text: edit?.from.after ?? ruleText(b), edit }];
    }),
    ...mine.flatMap((edit): Standing[] =>
      edit.rule.from.length > 0 ? [] : [{ sheet: edit.sheet, was: [], to: edit.rule.to, text: edit.from.after, edit }],
    ),
  ];
}

/**
 * A cell takes one validation: of the lines whose rules would take a cell another one holds once all of them stand, the
 * last is a problem, until none does.
 */
function oneEach(base: readonly RuleLine[], all: readonly RuleLine[], edits: SheetEdit[], problems: Problem[]): void {
  for (;;) {
    const now = standing(base, edits);
    const clashes = now.flatMap((one) => {
      const other = one.edit === null ? undefined : heldBy(one, now.filter((x) => x.sheet === one.sheet));
      return one.edit === null || other === undefined ? [] : [{ edit: one.edit, other }];
    });
    const last = clashes.reduce<(typeof clashes)[number] | undefined>(
      (a, b) => (a === undefined || Math.max(...b.edit.from.lines) >= Math.max(...a.edit.from.lines) ? b : a),
      undefined,
    );
    if (last === undefined) return;
    const { edit, other } = last;
    edits.splice(edits.indexOf(edit), 1);
    const line = all.findLast((l) => edit.from.lines.includes(l.line) && areasMeet(l.areas, other.to));
    problems.push({
      file: PATH,
      line: line?.line ?? Math.max(...edit.from.lines),
      text: line === undefined ? edit.from.after : ruleText(line),
      why:
        other.was.length === 0
          ? "another new list of this save takes some of these cells, and a cell takes one list"
          : heldWhy(other.to, other.text),
    });
  }
}

/** A stray line read as rule `b` with its words changed: what its cells take, or the words beside them, else a problem that says what to do. */
function rewordedEdit(r: RuleLine, b: RuleLine, edits: SheetEdit[], date1904: boolean): string | null {
  const [was, own] = [apart(b.words), apart(r.words)];
  const says = messagesAsked(was, own);
  const long = messagesProblem(says);
  if (long !== null) return long;
  const put = (asks: Asks): null => {
    const all = { ...asks, ...(says === undefined ? {} : { says }) };
    if (Object.keys(all).length > 0) edits.push(moveEdit(b, r.areas, [r.line], { ...all, line: r }));
    else if (!sameAreas(r.areas, b.areas)) edits.push(moveEdit(b, r.areas, [r.line]));
    return null;
  };
  if (own.takes === was.takes) return put({});
  const change = b.list === undefined ? null : listChange(b.list, own.takes);
  if (change !== null) return change.kind === "refused" ? change.why : put(change.kind === "write" ? { list: change.formula } : {});
  const list = b.list === undefined ? newListOf(own.takes) : null;
  if (list?.kind === "refused") return list.why;
  if (list?.kind === "write") return put({ takes: { type: "list", operator: null, formula1: list.formula, formula2: null } });
  const takes = takesOf(own.takes, date1904);
  if (takes !== null) return "why" in takes ? takes.why : put({ takes });
  return `its words are none a validation has: write a drop-down list, \`takes one of: Yes, No\`, or a limit, ${LIMITS}, or the line back as \`${ruleText(b)}\``;
}

/**
 * Rules with the same words: each keeps the line naming its own cells. A line naming cells none of them has is one
 * of them moved, so a rule that lost its line takes it; a rule left with no line goes; a line more than the rules
 * there are grows the first rule that stays.
 */
function twinEdits(twins: readonly RuleLine[], lines: readonly RuleLine[], edits: SheetEdit[]): void {
  const lost = twins.filter((b) => !lines.some((l) => sameAreas(l.areas, b.areas)));
  const free = lines.filter((l) => !twins.some((b) => sameAreas(l.areas, b.areas)));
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
  const lost = rules.filter((b) => !lines.some((l) => sameAreas(l.areas, b.areas)));
  const free = lines.filter((l) => !rules.some((b) => sameAreas(l.areas, b.areas)));
  const out = new Set<RuleLine>();
  for (const b of lost) {
    if (out.size >= lost.length - free.length) break;
    const mine = strays.filter(
      (s) => s.sheet === b.sheet && s.kind === b.kind && areasMeet(s.areas, b.areas) && !reworded.has(s),
    );
    const stray = mine.find((s) => sameAreas(s.areas, b.areas)) ?? mine[0];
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
    .filter((a, i, all) => all.findIndex((x) => sameAreas([x], [a])) === i);
  if (!sameAreas(to, b.areas))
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

/** A line in the words of a rule that keeps its own line, on another column its test would then ask other cells of. */
const apartOf = (l: RuleLine, rules: readonly RuleLine[], all: readonly RuleLine[]): boolean =>
  rules.length > 0 &&
  rules.every((b) => asksApart(b, l) && all.some((x) => keyOf(x) === keyOf(b) && sameAreas(x.areas, b.areas)));

const colourEdit = (made: SheetEdit | string, edits: SheetEdit[]): string | null => {
  if (typeof made === "string") return made;
  edits.push(made);
  return null;
};

/**
 * Each rule whose lines now cover other cells, as a move to the cells they name together; one whose words no line
 * holds is removed; a list's line with other choices on the list's cells gives it those, and leaves another list with
 * the same choices as it is. A list's line whose words no rule of the sheet has makes a new list, and a colour rule's
 * a new one or the rule on its cells in those words.
 */
export function ruleEdits(
  base: readonly RuleLine[],
  all: readonly RuleLine[],
  names: ReadonlySet<string>,
  edits: SheetEdit[],
  problems: Problem[],
  date1904: boolean,
): void {
  const groups = byKey(base);
  const others = new Set(all.filter((l) => apartOf(l, groups.get(keyOf(l)) ?? [], all)));
  const now = all.filter((l) => !others.has(l));
  const byWords = byKey(now);
  const strays = all.filter((r) => others.has(r) || !groups.has(keyOf(r)));
  const reworded = new Map<RuleLine, RuleLine>();
  for (const [key, rules] of groups) {
    const lines = byWords.get(key) ?? [];
    const taken = rewordedOf(rules, lines, strays, reworded);
    const rest = rules.filter((b) => !taken.has(b));
    const only = rules.length === 1 ? rest[0] : undefined;
    if (only !== undefined) movedEdit(only, lines, edits);
    else twinEdits(rest, lines, edits);
  }
  const ruleOf = (l: RuleLine): RuleLine | undefined =>
    others.has(l)
      ? undefined
      : (reworded.get(l) ??
        groups.get(keyOf(l))?.find((b) => sameAreas(b.areas, l.areas)) ??
        groups.get(keyOf(l))?.[0]);
  const colour = { base: base.filter((b) => b.kind === "conditional"), now: all, ruleOf, names };
  for (const r of strays) {
    const b = reworded.get(r);
    const why =
      r.kind === "conditional"
        ? colourEdit(b === undefined ? newColour(r, colour) : rewordedColour(r, b, colour), edits)
        : b === undefined
          ? newRule(r, base, edits, date1904)
          : rewordedEdit(r, b, edits, date1904);
    if (why !== null) problems.push({ file: PATH, line: r.line, text: ruleText(r), why });
  }
  oneEach(base, all, edits, problems);
}
