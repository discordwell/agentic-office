// The colour rules a save made or gave other words, found in the saved workbook: a rule's line there reads back as the
// rule it was written as, on its cells as the save's own rows and columns moved them.
import { formatA1, type Area, type RuleTest } from "@agentic-office/types";
import type { ConditionalFormat, SheetModel, WorkbookModel } from "../../core/sml/index.ts";
import type { SheetEdit } from "./edits.ts";
import { linesMoved } from "./lines-moved.ts";
import { grown } from "./new-looks.ts";
import { rulesIn, ruleTest } from "./rule-words.ts";

export type RuleEdit = Extract<SheetEdit, { kind: "rule" }>;

/** A rule the save made, as the saved workbook holds it. */
export interface HeldRule {
  readonly edit: RuleEdit;
  readonly sheet: SheetModel;
  readonly rule: ConditionalFormat;
  /** What each of its looks the save wrote tests, its formulas as the file has them; none for a scale or a bar. */
  readonly tests: readonly RuleTest[];
}

export const areasText = (areas: readonly Area[]): string => areas.map((a) => formatA1(a, null)).join(" ");

export const formulasOf = (t: RuleTest): readonly string[] =>
  t.test === "value" ? t.formulas : t.test === "formula" ? [t.formula] : [];

/** What a test asks, as text to compare; without its formulas where the save moved the cells they read. */
function asked(t: RuleTest, formulas: boolean): string {
  const read = formulasOf(t).join("|").replaceAll(/[$\s]/gu, "").toUpperCase();
  const rest = t.test === "value" || t.test === "formula" ? { ...t, formulas: [], formula: "" } : t;
  return `${JSON.stringify(rest)}${formulas ? read : ""}`;
}

/** The tests of a rule's looks from the words the folder shows it in; null for a scale, a bar or an icon set. */
const testsOf = (c: ConditionalFormat, names: ReadonlySet<string>): readonly (RuleTest | null)[] =>
  rulesIn(c.summary).map((part, k) => {
    const said = /(?:^|^.*? )when (.+)$/u.exec(part)?.[1] ?? part;
    return ["colorScale", "dataBar", "iconSet"].includes(c.rules[k]?.type ?? "") ? null : ruleTest(said, names);
  });

/** The rules the save's edits made; one the saved workbook no longer shows as written is left out. */
export function heldRules(
  written: readonly SheetEdit[],
  after: WorkbookModel,
  named: (sheet: string) => string,
): HeldRule[] {
  const names = new Set(after.names.map((n) => n.name.toLowerCase()));
  const taken = new Set<ConditionalFormat>();
  return written.flatMap((edit): HeldRule[] => {
    if (edit.kind !== "rule" || edit.rule.make === undefined) return [];
    const { make } = edit.rule;
    const sheet = after.sheets.find((s) => s.name === named(edit.sheet));
    const moves = linesMoved(written, edit.sheet);
    const to = areasText(edit.rule.to.flatMap((a) => (edit.late === true ? a : (grown(a, moves) ?? []))));
    const isIt = (c: ConditionalFormat): boolean => {
      const tests = testsOf(c, names);
      return make.every((r, k) => {
        const test = tests[k];
        if (r === null) return true;
        if (r.kind !== "look") return test === null;
        return test != null && asked(test, moves.length === 0) === asked(r.test, moves.length === 0);
      });
    };
    const rule = sheet?.conditional.find(
      (c) =>
        c.from === "main" &&
        !taken.has(c) &&
        c.rules.length === make.length &&
        areasText(c.at) === to &&
        isIt(c),
    );
    if (sheet === undefined || rule === undefined) return [];
    taken.add(rule);
    const tests = testsOf(rule, names).flatMap((t, k) => (make[k] == null || t === null ? [] : [t]));
    return [{ edit, sheet, rule, tests }];
  });
}
