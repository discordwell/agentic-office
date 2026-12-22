// The rule Markdown has under a table's first row, `|---|:-:|`: no row of the table, but what tells its first row from
// the rest and sets its columns' alignment.
export type RuleAlign = "left" | "center" | "right";

const RULE = /^ *(:?)-+(:?) *$/u;

/**
 * What each cell of a line under a table's first row says of its column, null for no alignment; null where the line is
 * a row. A cell of one or two dashes and no colon says that there is no value.
 */
export function headRule(cells: readonly string[]): readonly (RuleAlign | null)[] | null {
  const read = cells.map((c): RuleAlign | null | undefined => {
    const [all, from, to] = RULE.exec(c) ?? [];
    if (all === undefined || (from === "" && to === "" && all.trim().length < 3)) return undefined;
    return from === "" ? (to === "" ? null : "right") : to === "" ? "left" : "center";
  });
  return cells.length > 0 && read.every((a) => a !== undefined) ? read : null;
}
