// A colour rule's line as the save writes it: each formula checked against the workbook, its look found among the
// workbook's or added, and a cell that holds one limit for the whole range read as Excel's own box writes it, $H$1.
import type { RefusalReason } from "@agentic-office/contracts";
import { formatA1, type NewRule, type RangeAt, type RuleMove, type RuleTest } from "@agentic-office/types";
import { printWith, refText, tokenizeFormula } from "../formula/index.ts";
import { isFilled } from "../regions/index.ts";
import type { SheetModel } from "../sml/index.ts";
import type { PlanContext } from "./context.ts";
import type { RuleGrowth } from "./fill-rules.ts";
import { checkTest } from "./formula.ts";
import { ruleFormulaAt } from "./rule-anchor.ts";
import type { RuleMade } from "./rule-made.ts";

/** Rows of a range looked down for a second limit; a range longer than this is read as far. */
const LOOKED = 2_000;

/**
 * The formula with each cell that holds a limit for the whole range fixed, H1 as $H$1: one off the range that is
 * filled where every cell under it the range's other rows would read is empty. A column read a row at a time has more.
 */
function pinned(sheet: SheetModel, formula: string, a: RangeAt): string {
  const t = tokenizeFormula(formula);
  if (!t.ok || a.bottom === a.top) return formula;
  const filled = (row: number, col: number): boolean => {
    const c = sheet.cells.get(row, col);
    return c !== undefined && isFilled(c);
  };
  const last = Math.min(a.bottom, a.top + LOOKED);
  return printWith(t.tokens, (k) => {
    if (k.target.kind !== "cell") return null;
    const { row, col } = k.target.a;
    const inside = col.n >= a.left && col.n <= a.right && row.n >= a.top && row.n <= a.bottom;
    if (row.abs || inside || !filled(row.n, col.n)) return null;
    for (let r = a.top + 1; r <= last; r++) if (filled(row.n + r - a.top, col.n)) return null;
    const fixed = { row: { n: row.n, abs: true }, col: { n: col.n, abs: true } };
    return refText(k.prefix, { kind: "cell", a: fixed });
  });
}

/** The test's own formulas, as `map` gives each; null where it holds none. */
function withFormulas(t: RuleTest, map: (f: string) => string): RuleTest {
  if (t.test === "value") return { ...t, formulas: t.formulas.map(map) };
  return t.test === "formula" ? { ...t, formula: map(t.formula) } : t;
}

const formulasOf = (t: RuleTest): readonly string[] =>
  t.test === "value" ? t.formulas : t.test === "formula" ? [t.formula] : [];

/** One new rule checked, its formulas as the cell the file names first holds them, and its look's index. */
function plannedOne(
  ctx: PlanContext,
  sheet: SheetModel,
  r: RuleMove,
  rule: NewRule,
): { readonly rule: NewRule; readonly dxf: number | null } | RefusalReason {
  if (rule.kind !== "look") return { rule, dxf: null };
  const area = r.to[0];
  const address = r.to.map((a) => formatA1(a, sheet.name)).join(" ");
  const stored = new Map<string, string>();
  for (const f of formulasOf(rule.test)) {
    const checked = checkTest(f, sheet, ctx.model, address);
    if (!checked.ok) return checked.reason;
    const fixed = area === undefined ? checked.stored : pinned(sheet, checked.stored, area);
    stored.set(f, ruleFormulaAt(fixed, r.to, r.to));
  }
  const test = withFormulas(rule.test, (f) => stored.get(f) ?? f);
  const dxf = "dxf" in rule.look ? rule.look.dxf : ctx.styles.dxf(rule.look);
  return { rule: { ...rule, test }, dxf };
}

/** The rule's move as the writer takes it, with the rules it makes planned; or why one cannot be made. */
export function plannedRule(
  ctx: PlanContext,
  sheet: SheetModel,
  r: RuleMove,
): RuleGrowth | RefusalReason {
  const { make, first, takes, ...move } = r;
  if (takes !== undefined) {
    const stored: (string | null)[] = [];
    for (const f of [takes.formula1, takes.formula2]) {
      const checked = f?.startsWith("=") === true ? checkTest(f.slice(1), sheet, ctx.model, r.to.map((a) => formatA1(a, sheet.name)).join(" ")) : null;
      if (checked?.ok === false) return checked.reason;
      stored.push(checked === null ? f : ruleFormulaAt(checked.stored, r.to, r.to));
    }
    return { ...move, takes: { ...takes, formula1: stored[0] ?? "", formula2: stored[1] ?? null } };
  }
  if (make === undefined) return move;
  const rules: RuleMade["rules"][number][] = [];
  for (const rule of make) {
    const planned = rule === null ? null : plannedOne(ctx, sheet, r, rule);
    if (planned !== null && "code" in planned) return planned;
    rules.push(planned);
  }
  return { ...move, make: { rules, ...(first === undefined ? {} : { first }) } };
}
