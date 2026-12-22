// The number formats a save's cells took without a line for them: the form a number was typed in, or the format of the
// cells a formula written over a value reads.
import type { SheetApplied } from "@agentic-office/contracts";
import { parseA1 } from "@agentic-office/types";
import type { WorkbookModel } from "../../core/sml/index.ts";

type Note = SheetApplied["notes"][number];
type Took = Extract<Note, { note: "format_typed" | "format_taken" }>;

/** Whether a cell holds the format it took in the saved workbook: a later format line stands. */
function stillHeld(n: Took, after: WorkbookModel): boolean {
  const p = parseA1(n.at);
  const sheet = p.ok ? after.sheets.find((s) => s.name === p.sheet) : undefined;
  if (!p.ok || sheet === undefined) return true;
  const c = sheet.cells.get(p.range.top, p.range.left);
  return c !== undefined && after.styles.xf(c.xf)?.code === n.format;
}

/** One line a format, four cells named at most. */
function linesOf(took: readonly Took[], why: (one: boolean) => string): string[] {
  const by = new Map<string, string[]>();
  for (const n of took) by.set(n.format, [...(by.get(n.format) ?? []), n.at]);
  return [...by].map(([format, ats]) => {
    const named =
      ats.length <= 4
        ? ats.join(", ").replace(/, ([^,]*)$/u, " and $1")
        : `${ats.slice(0, 4).join(", ")} and ${ats.length - 4} more cells`;
    const one = ats.length === 1;
    return `${named} ${one ? "takes" : "take"} the number format ${format}, ${why(one)}, where ${one ? "it" : "each"} had none`;
  });
}

export function formatLines(notes: readonly Note[], after: WorkbookModel): string[] {
  const held = notes.filter(
    (n): n is Took =>
      (n.note === "format_typed" || n.note === "format_taken") && stillHeld(n, after),
  );
  return [
    ...linesOf(
      held.filter((n) => n.note === "format_typed"),
      () => "as typed",
    ),
    ...linesOf(
      held.filter((n) => n.note === "format_taken"),
      (one) => `as the cells ${one ? "its formula reads" : "their formulas read"} have`,
    ),
  ];
}
