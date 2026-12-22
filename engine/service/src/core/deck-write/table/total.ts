// A new table's last row that totals the rows above it is set apart by its style, bold under a rule (core/totals.ts).
import type { NewTable } from "@agentic-office/types";
import { isTotalled } from "../../totals.ts";
import type { TableLook } from "./look.ts";

/** The look of a new table of ao's own form, its last row set apart where it is the total and nowhere else. */
export function withTotal(look: TableLook, t: NewTable): TableLook {
  if (!look.grows) return look;
  const flags = look.flags.replace(' lastRow="1"', "");
  return { ...look, flags: isTotalled(t.rows, t.header) ? `${flags} lastRow="1"` : flags };
}
