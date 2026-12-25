// A colour rule whose formula speaks of the row above the one it colours, "$C1>150" on A2:D9: Excel reads a rule's
// formula as written for the first row of its range, so that each row takes the colour of the one before it.
import type { BookRead, Finding } from "@agentic-office/service/ao/check";
import { relativeForm, translateFormula } from "@agentic-office/service/core/formula";
import { formatA1 } from "@agentic-office/types";
import { fresh, type BookLook } from "./parts.ts";

/** Rows of a range from which on a rule is for the rows of a list. */
const ROWS = 3;
/** The rows a formula in its relative form speaks of, but for a fixed one: "R[-1]C3>150" of the one above, "RC3" of its own. */
const rowsOf = (relative: string): string[] => [...relative.replace(/"[^"]*"/gu, "").matchAll(/(?<![\p{L}\p{N}_.])R(\[-?\d+\]|(?=C))/gu)].map((m) => m[1] ?? "");

export const rulesRowOff = (at: BookLook): Finding[] =>
  fresh(at, ({ model }: BookRead) =>
    model.sheets.flatMap((sheet) =>
      sheet.conditional.flatMap(({ at: [range, more], rules }) =>
        rules.flatMap(({ type, formulas: [formula = ""] }): Finding[] => {
          if (type !== "expression" || range === undefined || more !== undefined || range.bottom - range.top + 1 < ROWS) return [];
          const first = { row: range.top, col: range.left };
          const rows = rowsOf(relativeForm(formula, first) ?? "");
          if (rows.length === 0 || rows.some((r) => r !== "[-1]")) return [];
          const own = translateFormula(formula, { row: 1, col: 1 }, { row: 2, col: 1 })?.text ?? "";
          return [
            {
              key: `rule a row off ${sheet.name} ${formula}`,
              at: `sheet "${sheet.name}", the colour rule of ${formatA1(range, null)}`,
              seen: `its formula, \`${formula}\`, is read for row ${range.top}, the first of its range, so each row is coloured by the one above it`,
              fix: `Write \`${own}\`, or say in your reply that the row above is meant`,
              rank: 1,
            },
          ];
        }),
      ),
    ),
  );
