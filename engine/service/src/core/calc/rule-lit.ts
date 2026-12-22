// Which cells a colour rule colours now: its test written as a formula for each cell of its ranges (rule-tests.ts), on
// a sheet of its own beside the workbook's, and worked out by the engine with the rest. A cell the test passes only
// because the cell it holds against another is empty counts apart: an empty cell is 0 to a test, so it is before any
// date.
import type { Calculator, OpenDocument } from "@agentic-office/contracts";
import { parseA1, quoteSheet, type CellAt, type RangeAt, type RuleTest, type SheetKey } from "@agentic-office/types";
import { printWith, refText, tokenizeFormula, translateFormula } from "../formula/index.ts";
import type { SheetModel, WorkbookModel } from "../sml/index.ts";
import { keyOf } from "./cells.ts";
import { crumbsOf } from "./last-sum.ts";
import { writeCalcPackage } from "./package.ts";
import { heldCell, readsWhole, testFormula } from "./rule-tests.ts";

/** A colour rule to work out: its test, written for the first cell of its ranges. */
export interface RuleAsked {
  readonly sheet: SheetModel;
  readonly to: readonly RangeAt[];
  readonly test: RuleTest;
}
export interface RuleLit {
  readonly cells: readonly CellAt[];
  /** How many of them pass as an empty cell is 0, and the test that leaves those out. */
  readonly empty: { readonly cells: number; readonly test: string } | null;
}

/** Cells of one rule worked out, at most: past it nothing is said, as each is a formula of the engine's. */
const MOST = 5_000;
/** The same for a test that reads the whole range for each cell, a rank or a count. */
const MOST_READING_ALL = 1_500;

/** The formula with each of its references given the sheet it is on, as a sheet beside it reads them. */
function onSheet(formula: string, sheet: string): string {
  const t = tokenizeFormula(formula);
  if (!t.ok) return formula;
  const prefix = { book: null, first: sheet, last: null, quoted: quoteSheet(sheet) !== sheet };
  return printWith(t.tokens, (k) =>
    k.prefix !== null || k.target.kind === "name" || k.target.kind === "structured"
      ? null
      : refText(prefix, k.target),
  );
}

interface Probe {
  readonly at: CellAt;
  readonly formula: string;
  /** The cell the test holds against another, where it is a single one. */
  readonly held: string | null;
}

/** The rule's test for each of its cells; null where the test or its size leaves it unsaid. */
function probesOf(r: RuleAsked): readonly Probe[] | null {
  const first = r.to[0];
  const formula = testFormula(r.test, r.to);
  const all = r.to.reduce((n, a) => n + (a.bottom - a.top + 1) * (a.right - a.left + 1), 0);
  if (first === undefined || formula === null) return null;
  if (all > (readsWhole(r.test) ? MOST_READING_ALL : MOST)) return null;
  const from = { row: first.top, col: first.left };
  const held = heldCell(r.test, r.to);
  const out: Probe[] = [];
  for (const a of r.to)
    for (let row = a.top; row <= a.bottom; row++)
      for (let col = a.left; col <= a.right; col++) {
        const f = translateFormula(formula, from, { row, col });
        if (f === null || f.offGrid > 0) return null;
        const own = held === null ? null : (translateFormula(held, from, { row, col })?.text ?? null);
        out.push({
          at: { sheet: r.sheet.key, row, col },
          formula: onSheet(f.text, r.sheet.name),
          held: own,
        });
      }
  return out;
}

function isEmpty(sheet: SheetModel, ref: string | null): boolean {
  const p = ref === null ? null : parseA1(ref.replaceAll("$", ""));
  if (p?.ok !== true) return false;
  const c = sheet.cells.get(p.range.top, p.range.left);
  return c === undefined || c.input.kind === "empty";
}

/** A sheet name for the k-th rule's formulas that no sheet of the workbook has. */
function probeName(model: WorkbookModel, k: number): string {
  let name = `ao rule ${k + 1}`;
  while (model.sheets.some((s) => s.name.toLowerCase() === name.toLowerCase())) name = `${name}'`;
  return name;
}

/** What each rule colours in the workbook as it is, in the order asked; null for one that is not worked out. */
export async function rulesLit(
  calculator: Calculator,
  doc: OpenDocument,
  model: WorkbookModel,
  rules: readonly RuleAsked[],
  deadlineMs: number,
): Promise<readonly (RuleLit | null)[]> {
  const asked = rules.map(probesOf);
  const none = rules.map(() => null);
  if (deadlineMs <= 0 || asked.every((p) => p === null)) return none;
  const started = performance.now();
  const top = model.sheets.reduce((n, s) => Math.max(n, Number(s.key)), 0);
  const keyAt = (k: number): SheetKey => (top + k + 1) as SheetKey;
  const probes = asked.map((cells, k) => ({
    name: probeName(model, k),
    key: keyAt(k),
    cells: (cells ?? []).map((c) => ({ row: c.at.row, col: c.at.col, formula: c.formula })),
  }));
  const evaluated = (crumbs: ReadonlySet<string>): ReturnType<Calculator["evaluate"]> => {
    const pkg = writeCalcPackage(doc, model, { formulas: new Map(), probes, crumbs });
    return calculator.evaluate(pkg, deadlineMs - (performance.now() - started));
  };
  let worked = await evaluated(new Set());
  if (!worked.ok) return none;
  // A test reads the 0 the cell holds, not the crumb its sum leaves.
  const crumbs = new Set(crumbsOf(model, worked.values));
  if (crumbs.size > 0) worked = await evaluated(crumbs);
  if (!worked.ok) return none;
  const { values } = worked;
  return rules.map((r, k): RuleLit | null => {
    const cells = asked[k];
    if (cells === null || cells === undefined) return null;
    const lit = cells.filter((p) => {
      const v = values.get(keyOf({ ...p.at, sheet: keyAt(k) }));
      return (v?.kind === "bool" && v.b) || (v?.kind === "number" && v.n !== 0);
    });
    const empty = lit.filter((p) => isEmpty(r.sheet, p.held)).length;
    const held = heldCell(r.test, r.to);
    return {
      cells: lit.map((p) => p.at),
      empty:
        empty === 0 || held === null
          ? null
          : { cells: empty, test: `AND(${held}<>"",${testFormula(r.test, r.to) ?? ""})` },
    };
  });
}
