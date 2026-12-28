// What every sheet operation of tabs/ shares: the op's shape, the sheet it names, the holders asked for a
// rename or a delete, and the receipt's facts.
import type {
  RefusalReason,
  SheetRemovedShift,
  SheetRenameShift,
  StructureFact,
} from "@agentic-office/contracts";
import type { CellAt, OpId, PartName, SheetKey, TabOp } from "@agentic-office/types";
import { rewriteAll, type Rewritten, type TabChange } from "../../refs/index.ts";
import type { SheetModel } from "../../sml/index.ts";
import type { SheetDraft } from "../types.ts";

export type TabEditOp = Extract<
  TabOp,
  { readonly op: "rename_sheet" | "move_sheet" | "delete_sheet" }
>;

/** One sheet operation done: the draft it left, the parts it changed or removed, and what the receipt says. */
export interface TabStep {
  readonly book: SheetDraft;
  readonly parts: readonly PartName[];
  readonly fact: StructureFact;
  readonly rename: SheetRenameShift | null;
  readonly removed: SheetRemovedShift | null;
  /** The formula cells that named a sheet taken out knowingly, and have #REF! there. */
  readonly lost?: readonly CellAt[];
}

export interface TabCall {
  readonly id: OpId;
  readonly index: number;
}

export const fault = (id: string): RefusalReason => ({
  code: "core_fault",
  guard: "post_write_check",
  id,
});

/** The sheet the op names, in a workbook that can be written; or the refusal. */
export function tabSheet(book: SheetDraft, key: SheetKey): SheetModel | RefusalReason {
  const sheet = book.model.sheets.find((s) => s.key === key);
  if (sheet === undefined)
    return {
      code: "sheet_not_found",
      sheet: String(key),
      candidates: book.model.sheets.map((s) => s.name),
    };
  if (book.model.strict)
    return { code: "unsupported_in_v1", capability: "strict_write", anchor: null };
  return sheet;
}

/** Every holder's rewrite of a rename or a delete, or the refusal of one; a holder that cannot read a part faults. */
export function rewritten(book: SheetDraft, c: TabChange): Rewritten | RefusalReason {
  try {
    const r = rewriteAll(book, c);
    return "refused" in r ? r.refused : r;
  } catch (error) {
    if (error instanceof RangeError) return fault(`holders: ${error.message}`);
    throw error;
  }
}

const REWRITES = 40;
const RANGE_KINDS = ["conditional", "validation", "hyperlinks"];
const PART_KINDS = ["ext_x14", "drawings", "chart_series", "pivot_sources"];

/** A sheet operation's structure fact: what it did, and every reference it rewrote, by holder. */
export function factOf(
  id: OpId,
  what: string,
  rw: Rewritten | null,
  removed: readonly string[],
): StructureFact {
  const n = (kinds: readonly string[]): number =>
    kinds.reduce((sum, k) => sum + (rw?.counts[k] ?? 0), 0);
  return {
    op: id,
    what,
    moved: "no cell moved",
    rewritten: {
      formulas: n(["cells"]),
      names: n(["names"]),
      ranges: n(RANGE_KINDS),
      tables: n(["tables"]),
      keptParts: n(PART_KINDS),
    },
    rewrites: (rw?.rewrites ?? [])
      .slice(0, REWRITES)
      .map((r) => ({ at: r.at, holder: r.holder, now: r.now, where: r.where })),
    widened: [],
    removed,
    facts: [],
  };
}
