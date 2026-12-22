// Which rule a move of one means: a sheet may hold several conditional formats on the same cells, each an element of
// its own with the same sqref, so a rule is named by its cells and by which of those on them it is, in the file's order.
import { formatA1, type Area } from "@agentic-office/types";

export const sameAreas = (a: readonly Area[], b: readonly Area[]): boolean =>
  a.length === b.length && a.every((x, i) => formatA1(x, null) === formatA1(b[i] ?? x, null));

/** Each rule with which it is of those on its cells, from 0. */
export function withNth<T extends { readonly at: readonly Area[] }>(
  rules: readonly T[],
): { readonly rule: T; readonly nth: number }[] {
  const seen = new Map<string, number>();
  return rules.map((rule) => {
    const cells = rule.at.map((a) => formatA1(a, null)).join(" ");
    const nth = seen.get(cells) ?? 0;
    seen.set(cells, nth + 1);
    return { rule, nth };
  });
}

/** The rule on the cells `at` that is the `nth` of them; none given: the first. */
export const nthOn = <T>(
  rules: readonly T[],
  areasOf: (rule: T) => readonly Area[] | null,
  { from, nth = 0 }: { readonly from: readonly Area[]; readonly nth?: number | undefined },
): T | undefined =>
  rules.filter((r) => {
    const areas = areasOf(r);
    return areas !== null && sameAreas(areas, from);
  })[nth];
