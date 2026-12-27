// Values that a change wrote into cells whose drop-down list or input rule does not take them, and a new rule that does
// not take what stands there: Excel refuses such a value where a person types it, and says nothing of one in a file.
import { sheetsNow, type Finding } from "@agentic-office/service/ao/check";
import { isFilled, regionsOf, ruleText, takes, validationAt } from "@agentic-office/service/core/regions";
import type { CellModel, SheetModel, Validation, WorkbookModel } from "@agentic-office/service/core/sml";
import { oldOf } from "./book-columns.ts";
import { grownLists, isUnder } from "./book-list-grown.ts";
import { cellsOn, listed } from "./book-places.ts";
import { once, type BookLook } from "./parts.ts";

/** The values named; past these they are counted. */
const NAMED = 3;

const valueSaid = ({ input }: CellModel): string => (input.kind === "text" ? `"${input.s}"` : input.kind === "number" ? String(input.n) : "");

interface Off {
  readonly cell: CellModel;
  readonly rule: Validation;
  /** Whether the cell held it before the change. */
  readonly stood?: boolean;
}

/** The typed values of a sheet that their rule does not take. */
function offIn(model: WorkbookModel, sheet: SheetModel): Off[] {
  if (sheet.validations.length === 0) return [];
  return sheet.cells.rowNumbers().flatMap((r) =>
    sheet.cells.row(r).flatMap((cell): Off[] => {
      const { input } = cell;
      if (!isFilled(cell) || cell.formula !== null || (input.kind !== "text" && input.kind !== "number")) return [];
      const rule = validationAt(sheet, r, cell.at.col);
      return rule === null || takes(model, sheet, rule, input) !== false ? [] : [{ cell, rule }];
    }),
  );
}

/** Those that did not stand so before, under the same rule. Under one that stayed on its cells as the rows moved, it is the rule that has to move, and book-left-marks.ts says so. */
function offOn(was: WorkbookModel, now: WorkbookModel, old: SheetModel, sheet: SheetModel): Off[] {
  const from = once(() => oldOf(old, sheet));
  return offIn(now, sheet).flatMap(({ cell, rule }): Off[] => {
    const before = from()(cell);
    const then = before === undefined ? null : validationAt(old, before.at.row, before.at.col);
    const stood = JSON.stringify(before?.input) === JSON.stringify(cell.input);
    const isMoved = stood && before !== undefined && before.at.row !== cell.at.row;
    if (isMoved && old.validations.some((v) => JSON.stringify(v.at) === JSON.stringify(rule.at) && ruleText(was, old, v) === ruleText(now, sheet, rule))) return [];
    return then !== null && ruleText(was, old, then) === ruleText(now, sheet, rule) && stood ? [] : [{ cell, rule, stood }];
  });
}

/** Those that are no heading over what a rule set on the whole column is for, and that no rule lets in, as the file's people used one before. */
function amiss(was: WorkbookModel, now: WorkbookModel, old: SheetModel, sheet: SheetModel, off: readonly Off[]): readonly Off[] {
  if (off.length === 0) return off;
  const tables = regionsOf(sheet, now);
  const isHeading = ({ cell: { at } }: Off): boolean => tables.some((t) => t.headerRow === at.row && t.range.left <= at.col && at.col <= t.range.right);
  const free = once(() => new Set(old.validations.some((v) => !v.stops) ? offIn(was, old).filter((o) => !o.rule.stops).map((o) => o.rule.type) : []));
  return off.filter((o) => !isHeading(o) && (o.rule.stops || !free().has(o.rule.type)));
}

function finding(now: WorkbookModel, sheet: SheetModel, off: readonly Off[]): Finding[] {
  const [first] = off;
  if (first === undefined) return [];
  const [values, one] = [[...new Set(off.map((o) => valueSaid(o.cell)))], off.length === 1];
  const named = values.length > NAMED ? `${values.slice(0, NAMED).join(", ")} and ${values.length - NAMED} more` : listed(values);
  const list = first.rule.type === "list";
  const write = off.every((o) => o.stood) ? "Leave what was entered before the rule and say so in your reply" : "Write a value that the rule takes";
  const [own, rule] = [one ? "its" : "their", ruleText(now, sheet, first.rule).replace(/^list: /u, "").replace(/^list from (.*?): (.*)$/u, "$2, from $1")];
  return [
    {
      ...{ key: `off its rule ${sheet.name} ${rule}`, at: cellsOn(sheet.name, off.map((o) => o.cell.at)), rank: 2 },
      seen: `${one ? "it holds" : "they hold"} ${named}, which ${own} ${list ? "drop-down list does not offer" : "input rule does not take"} (${rule})`,
      fix: list ? "Write one that it offers, or add it to the list where it belongs there" : `${write}, or widen the rule where the request asks for it`,
    },
  ];
}

export function offRules(look: BookLook): Finding[] {
  const { was, now } = look;
  if (was === null) return [];
  // An entry that stands right under the list's choices is no wrong one: the list leaves it out, which is said of the list.
  const isShort = ({ cell, rule }: Off): boolean => cell.input.kind === "text" && grownLists(look).some((g) => g.rule === rule && isUnder(now.model, g, valueSaid(cell).slice(1, -1)));
  return [...sheetsNow(was.model, now.model)].flatMap(([old, sheet]) =>
    [...Map.groupBy(amiss(was.model, now.model, old, sheet, offOn(was.model, now.model, old, sheet)).filter((o) => !isShort(o)), (o) => ruleText(now.model, sheet, o.rule)).values()].flatMap((off) => finding(now.model, sheet, off)),
  );
}
