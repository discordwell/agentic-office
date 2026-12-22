// The save's line on cells whose values the reader's region decides.
import type { SheetApplied } from "@agentic-office/contracts";

export type Regional = NonNullable<Extract<SheetApplied["recalc"], { ran: true }>["regional"]>[number];
const REGION: Readonly<Record<Regional["region"], string>> = {
  day_first:
    "a date in numbers, whose day and month a region that writes the day first reads swapped",
  currency: "a sum in a currency other than $ and €, which only a region of that currency reads",
  decimal_comma:
    "a number with a decimal comma, which only a region that writes one reads as that number",
};

/** One line for the save: the cells whose values the reader's region decides, and why the first does. */
export function regionLine(cells: readonly Regional[]): string | null {
  const first = cells[0];
  if (first === undefined) return null;
  const ats = cells.map((c) => c.at);
  const named =
    ats.length <= 4
      ? ats.join(", ").replace(/, ([^,]*)$/u, " and $1")
      : `${ats.slice(0, 4).join(", ")} and ${ats.length - 4} more cells`;
  const one = cells.length === 1;
  return `${named} ${one ? "reads" : "read"} "${first.text}", ${REGION[first.region]}: ${one ? "its value depends" : "their values depend"} on the reader's region, and ao shows what a US English Excel shows`;
}
