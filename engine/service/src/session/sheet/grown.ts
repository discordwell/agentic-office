// The formulas a structural op grew over its lines, as the receipt names them: by their addresses in the saved file.
import type { StructureFact } from "@agentic-office/contracts";
import { formatA1, type CellAt } from "@agentic-office/types";
import { shownFormula } from "../../core/formula/index.ts";
import { cellThrough } from "../../core/refs/plan.ts";
import type { HolderChange } from "../../core/refs/types.ts";
import type { WorkbookModel } from "../../core/sml/index.ts";

/** The cell a fact names, "Sales!C7", in `model`; null for text that names none of its cells. */
export function cellOf(model: WorkbookModel, text: string): CellAt | null {
  const bang = text.lastIndexOf("!");
  const name = (bang < 0 ? "" : text.slice(0, bang))
    .replace(/^'(.*)'$/u, "$1")
    .replaceAll("''", "'");
  const s = model.sheets.find((x) => x.name === name);
  const m = /^\$?([A-Z]+)\$?(\d+)$/u.exec(text.slice(bang + 1));
  if (s === undefined || m === null) return null;
  let col = 0;
  for (const ch of m[1] ?? "") col = col * 26 + ch.charCodeAt(0) - 64;
  return { sheet: s.key, row: Number(m[2]), col };
}

/**
 * The formulas an insert grew over its lines, each where the batch's later changes leave it and as the saved file holds
 * it: the insert's own step has it in that step's numbers. One a later change deletes is left out.
 */
export function grownNow(
  after: WorkbookModel,
  grown: StructureFact["widened"],
  later: readonly HolderChange[],
): StructureFact["widened"] {
  return grown.flatMap((w) => {
    const was = cellOf(after, w.at);
    const now = was === null ? null : cellThrough(was, later);
    if (was === null) return [w];
    if (now === null) return [];
    const sheet = after.sheets.find((x) => x.key === now.sheet);
    const holds = sheet?.cells.get(now.row, now.col)?.formula?.stored;
    const area = { top: now.row, left: now.col, bottom: now.row, right: now.col };
    const at = formatA1(area, sheet?.name ?? null);
    return [holds === undefined ? w : { at, from: w.from, to: `=${shownFormula(holds)}` }];
  });
}
