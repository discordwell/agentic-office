// A cell takes one validation: a file that gives it two is one Excel repairs, by taking validations out. Which cells
// each of a sheet's validations holds once a batch's growths, moves and new lists stand, and which of them would take a
// cell another holds.
import type { RefusalReason } from "@agentic-office/contracts";
import { formatA1, type Area } from "@agentic-office/types";
import type { SheetModel, WorkbookModel } from "../sml/index.ts";
import type { RuleGrowth } from "./fill-rules.ts";
import { sameAreas, withNth } from "./rule-nth.ts";

const crosses = (a: Area, b: Area): boolean =>
  a.left <= b.right && b.left <= a.right && a.top <= b.bottom && b.top <= a.bottom;

export const areasMeet = (a: readonly Area[], b: readonly Area[]): boolean =>
  a.some((x) => b.some((y) => crosses(x, y)));

/** The rectangles left of `a` once the cells of `c` are out: above it, under it, and beside it. */
function outside<T extends Area>(a: T, c: Area): T[] {
  if (!crosses(a, c)) return [a];
  const beside = { top: Math.max(a.top, c.top), bottom: Math.min(a.bottom, c.bottom) };
  return [
    { ...a, bottom: c.top - 1 },
    { ...a, top: c.bottom + 1 },
    { ...a, ...beside, right: c.left - 1 },
    { ...a, ...beside, left: c.right + 1 },
  ].filter((x) => x.top <= x.bottom && x.left <= x.right);
}

/** `areas` without the cells of `cut`. */
export const areasWithout = <T extends Area>(areas: readonly T[], cut: readonly Area[]): T[] =>
  cut.reduce<T[]>((left, c) => left.flatMap((a) => outside(a, c)), [...areas]);

/** The cells a rule held before the batch, none for a new one, and those it holds after it. */
export interface Held {
  readonly was: readonly Area[];
  readonly to: readonly Area[];
}

/** Another rule of `all` that holds a cell `one` gains; cells the file itself gave to both are left as they are. */
export function heldBy<T extends Held>(one: T, all: readonly T[]): T | undefined {
  const gained = areasWithout(one.to, one.was);
  return all.find((o) => o !== one && areasMeet(gained, o.to));
}

/** The sheet's validations with the batch's `rules` made, each with the one that changed it; the new ones last. */
export function validationsHeld(
  sheet: SheetModel,
  rules: readonly RuleGrowth[],
): (Held & { readonly by: RuleGrowth | null })[] {
  const mine = rules.filter((r) => r.sheet === sheet.key && r.kind === "validation");
  const main = withNth(sheet.validations.filter((v) => v.from === "main")).map(({ rule, nth }) => {
    const by = mine.findLast((r) => r.from.length > 0 && (r.nth ?? 0) === nth && sameAreas(r.from, rule.at));
    return { was: rule.at, to: by?.to ?? rule.at, by: by ?? null };
  });
  const kept = sheet.validations.flatMap((v) => (v.from === "main" ? [] : [{ was: v.at, to: v.at, by: null }]));
  const made = mine.flatMap((r) => (r.from.length > 0 ? [] : [{ was: [], to: r.to, by: r }]));
  return [...main, ...kept, ...made];
}

// Its fields are the call's, which a save's folder does not show: ao/xlsx/refusals.ts leaves out an expected that
// says it names fields.
export const NEW_LIST =
  'a new rule as a drop-down list on cells no validation covers, its fields no `from`, `to` its cells, `list` its choices, \'"Yes,No"\' or a range';

/**
 * The last of a batch's rules that would give a cell a second validation once all of them stand, and the refusal of it;
 * null for none. `path`: the rule's place in its operation.
 */
export function secondValidation(
  model: WorkbookModel,
  rules: readonly RuleGrowth[],
  path: (r: RuleGrowth) => string,
): { readonly rule: RuleGrowth; readonly reason: RefusalReason } | null {
  for (const rule of rules.toReversed()) {
    const sheet = rule.kind === "validation" ? model.sheets.find((s) => s.key === rule.sheet) : undefined;
    const held = sheet === undefined ? [] : validationsHeld(sheet, rules);
    const own = held.find((h) => h.by === rule);
    const other = own === undefined ? undefined : heldBy(own, held);
    if (other === undefined) continue;
    const at = other.to.map((a) => formatA1(a, null)).join(" ");
    const problem =
      other.was.length === 0
        ? "two new lists take the same cells, and a cell takes one"
        : `${at} has a validation already, and a cell takes one`;
    const expected = rule.from.length === 0 ? NEW_LIST : "cells no other validation covers";
    return { rule, reason: { code: "invalid_input", issues: [{ path: path(rule), problem, expected, didYouMean: null }] } };
  }
  return null;
}
