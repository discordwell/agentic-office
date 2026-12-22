// The merges a sheet loses and takes. A value given to a cell of a merge past its first has no place in the file while
// the merge stands, so the merge goes, as Excel's Unmerge Cells takes it off, and each cell keeps its look. A format op
// merges cells or parts them again (ECMA-376 Part 1, 18.3.1.55 mergeCells): a merge keeps its first cell alone, so one
// over other cells that hold something is refused with those cells, as is one over a table's cells, which Excel merges
// none of, and one that cuts another in two; a merge inside the new one gives way to it. A mergeCells left with no
// mergeCell goes too, since it needs one.
import type { RefusalReason } from "@agentic-office/contracts";
import { columnLetters, formatA1, type Area, type RangeAt, type RuleMove } from "@agentic-office/types";
import { attrAt, attrSplice, childNamed, childrenNamed, removal } from "../refs/sheet-xml.ts";
import { isFilled } from "../regions/grid.ts";
import { PRINTING_ON, slot } from "../sheet-write/page-settings.ts";
import { cellPrefix } from "../sheet-write/rows.ts";
import type { SheetModel } from "../sml/index.ts";
import { elementRange, type XmlSplice, type XmlTokens } from "../xml/index.ts";
import type { PlanContext } from "./context.ts";
import type { RuleGrowth } from "./fill-rules.ts";

const a1 = (a: Area): string => formatA1(a, null);
const within = (a: Area, b: Area): boolean =>
  a.left >= b.left && a.right <= b.right && a.top >= b.top && a.bottom <= b.bottom;
const meets = (a: Area, b: Area): boolean =>
  a.left <= b.right && b.left <= a.right && a.top <= b.bottom && b.top <= a.bottom;

export const undoing = (merges: Iterable<RangeAt>): RuleGrowth[] =>
  [...merges].map((m) => ({ sheet: m.sheet, kind: "merge", from: [m], to: [] }));

/** The cells of `r` past its first that hold something once the batch's earlier ops are in, "B1 and C1"; null for none. */
function othersFilled(ctx: PlanContext, sheet: SheetModel, r: Area): string | null {
  const held = sheet.cells.rowNumbers().flatMap((row) => sheet.cells.row(row).filter(isFilled).map((c) => c.at));
  const kept = held.filter((c) => ctx.holdsBefore?.({ ...c, sheet: sheet.key }) !== false);
  const written = (ctx.writtenBefore?.(sheet.key) ?? []).filter((c) => ctx.holdsBefore?.(c) === true);
  const inside = [...kept, ...written].filter(
    (c) => within({ top: c.row, bottom: c.row, left: c.col, right: c.col }, r) && (c.row !== r.top || c.col !== r.left),
  );
  const at = [...new Set(inside.toSorted((x, y) => x.row - y.row || x.col - y.col).map((c) => `${columnLetters(c.col)}${c.row}`))];
  if (at.length === 0) return null;
  return at.length > 4 ? `${at.slice(0, 3).join(", ")} and ${at.length - 3} more` : at.join(", ").replace(/, ([^,]+)$/u, " and $1");
}

/** Why the cells of `r` cannot be merged, and what to ask in its place; null where they can. */
function cannot(ctx: PlanContext, sheet: SheetModel, merges: readonly Area[], r: Area): readonly [string, string] | null {
  if (r.top === r.bottom && r.left === r.right) return [`${a1(r)} is one cell`, "a range of cells, as A1:D1"];
  const table = sheet.tables.find((t) => meets(t.range, r));
  if (table !== undefined)
    return [`${a1(r)} is in the table ${table.name} on ${a1(table.range)}, and Excel merges no cells of a table`, "cells outside it"];
  const cut = merges.find((m) => meets(m, r) && !within(m, r));
  if (cut !== undefined)
    return [`${a1(r)} cuts the merged cells ${a1(cut)} in two`, `a range that holds ${a1(cut)} whole, or cells outside it`];
  const others = othersFilled(ctx, sheet, r);
  return others === null
    ? null
    : [`merged, ${a1(r)} would keep only what its first cell holds and lose what is in ${others}`, `a range whose other cells are empty, or those cells emptied first`];
}

/** The merge a format op asks as the sheet is after `asked`, the op's merges before it; or why it cannot be. */
export function plannedMerge(ctx: PlanContext, sheet: SheetModel, r: RuleMove, k: number, asked: readonly RuleGrowth[]): RuleGrowth | RefusalReason {
  const invalid = (side: "from" | "to", [problem, expected]: readonly [string, string]): RefusalReason => ({
    code: "invalid_input",
    issues: [{ path: `rules[${k}].${side}`, problem, expected, didYouMean: null }],
  });
  const before = asked.filter((x) => x.sheet === r.sheet && x.kind === "merge");
  const off = new Set(before.flatMap((x) => x.from.map(a1)));
  const now: Area[] = [...sheet.merges, ...before.flatMap((x) => x.to)].filter((m) => !off.has(a1(m)));
  const own = { sheet: r.sheet, kind: "merge", asked: true } as const;
  const at = (areas: readonly Area[]): RangeAt[] => areas.map((a) => ({ ...a, sheet: r.sheet }));
  const [to] = r.to;
  if (to === undefined) {
    const gone = now.filter((m) => r.from.some((f) => meets(m, f)));
    // A value the batch gives one of its cells may have parted it already.
    const parted = before.some((x) => x.from.some((m) => r.from.some((f) => meets(m, f))));
    if (gone.length === 0 && !parted) return invalid("from", [`${sheet.name} has no merged cells on ${r.from.map(a1).join(" ")}`, "cells a merge of the sheet holds"]);
    return { ...own, from: at(gone), to: [] };
  }
  if (now.some((m) => a1(m) === a1(to))) return { ...own, from: [], to: [] };
  const why = cannot(ctx, sheet, now, to);
  return why === null ? { ...own, from: at(now.filter((m) => within(m, to))), to: [to] } : invalid("to", why);
}

/** What CT_Worksheet has after its merges (ECMA-376 Part 1, 18.3.1.99). */
export const AFTER_MERGES: readonly string[] = ["phoneticPr", "conditionalFormatting", "dataValidations", "hyperlinks", ...PRINTING_ON];

/** The sheet part's splices that take the merges `gone` off it and put `made` on it. */
export function mergeSplices(t: XmlTokens, gone: readonly RangeAt[], made: readonly RangeAt[]): XmlSplice[] {
  const list = childNamed(t, t.root, "mergeCells");
  const refs = new Set(gone.map(a1));
  const all = list === undefined ? [] : childrenNamed(t, list, "mergeCell");
  const off = all.filter((el) => refs.has((attrAt(t, el, "ref")?.value ?? "").replaceAll("$", "")));
  if (off.length + made.length === 0) return [];
  const p = cellPrefix(t);
  const own = made.map((r) => `<${p}mergeCell ref="${a1(r)}"/>`).join("");
  const count = String(all.length - off.length + made.length);
  const whole = `<${p}mergeCells count="${count}">${own}</${p}mergeCells>`;
  if (list === undefined) {
    const at = slot(t, t.root, AFTER_MERGES);
    return [{ from: at, to: at, text: whole }];
  }
  if (off.length === all.length) return [made.length === 0 ? removal(t, list) : { ...elementRange(t, list), text: whole }];
  const end = t.start[t.pair[list] ?? list] ?? 0;
  return [
    ...(attrAt(t, list, "count") === null ? [] : [attrSplice(t, list, "count", count)]),
    ...off.map((el) => removal(t, el)),
    ...(own === "" ? [] : [{ from: end, to: end, text: own }]),
  ];
}
