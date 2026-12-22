// A save's calls in the core batches they go in: one batch for the save, but where one batch would not do what the
// calls did one after another. Sheets added, renamed or moved go first, and deleted last, each alone: a cell names a
// sheet by the name the save gives it. A rule moved on a sheet the save fills goes before the fills, which would grow
// it where the file held it. Rows and columns inserted or deleted go after the rest when the save adds a chart or a
// note, whose places the core does not move through a batch's own inserts, or writes a cell of a line it deletes.
import { parseA1 } from "@agentic-office/types";
import type { Call, Item } from "./calls.ts";

const isLines = (c: Call): boolean =>
  c.tool === "sheet.insert" ||
  c.tool === "sheet.delete" ||
  (c.tool === "batch" && c.items.some((i) => i.edit.kind === "insert" || i.edit.kind === "delete"));
const isRules = (c: Call): boolean =>
  c.tool === "batch" && c.items.every((i) => i.edit.kind === "rule" && i.edit.rule.kind !== "merge");
const deletes = (c: Call): boolean =>
  c.items.some((i) => i.edit.kind === "tab" && i.edit.item.delete !== undefined);

type Delete = Extract<Item["edit"], { kind: "delete" }>;

/** Whether an item writes a cell of a line one of the save's `deletes` of its sheet takes out. */
function inDeleted(i: Item, deletes: readonly Delete[]): boolean {
  const at = i.wire["at"] ?? i.wire["range"];
  const p = typeof at === "string" ? parseA1(at) : null;
  if (p?.ok !== true || !("sheet" in i.edit)) return false;
  const sheet = i.edit.sheet;
  return deletes.some((e) => {
    if (e.sheet !== sheet) return false;
    const [lo, hi] =
      e.axis === "rows" ? [p.range.top, p.range.bottom] : [p.range.left, p.range.right];
    return lo <= e.last && hi >= e.first;
  });
}

/** The calls, in their order, as the batches they go in. */
export function batchesOf(calls: readonly Call[]): Call[][] {
  const filled = new Set(calls.flatMap((c) => (c.tool === "sheet.fill" ? [c.sheet] : [])));
  const cells = calls.filter((c) => !isLines(c) && c.tool !== "sheet.tabs");
  const cut = calls.flatMap((c) =>
    c.items.flatMap((i) => (i.edit.kind === "delete" ? [i.edit] : [])),
  );
  const apart =
    cells.some((c) => c.items.some((i) => i.field === "charts" || i.field === "notes")) ||
    cells.some((c) => c.items.some((i) => inDeleted(i, cut)));
  const first: Call[] = [];
  const last: Call[] = [];
  const rules: Call[] = [];
  const main: Call[] = [];
  const lines: Call[] = [];
  for (const c of calls) {
    if (c.tool === "sheet.tabs") (deletes(c) ? last : first).push(c);
    else if (isRules(c) && filled.has(c.sheet)) rules.push(c);
    else if (isLines(c) && apart) lines.push(c);
    else main.push(c);
  }
  return [...first.map((c) => [c]), rules, main, lines, ...last.map((c) => [c])].filter(
    (b) => b.length > 0,
  );
}
