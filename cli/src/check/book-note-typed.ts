// A note on a cell that says its figure was typed in, "Typed in so it can't move", where the change put a formula: who
// reads the note takes the figure for fixed.
import { cut, sheetsNow, type Finding } from "@agentic-office/service/ao/check";
import { formatA1 } from "@agentic-office/types";
import type { BookLook } from "./parts.ts";

const TYPED = /\b(?:typed(?: in)?|typed by hand|hard-?coded|entered (?:by hand|manually)|manually entered)\b/iu;
/** "Do not have this typed in", "was typed in before": nothing said of the cell as it is. */
const OTHERWISE = /\b(?:not|never|no longer|used to|before|until|previously)\b|n['’]t (?:be )?(?:typed|hard|entered)/iu;
const a1 = ({ row, col }: { readonly row: number; readonly col: number }): string => formatA1({ top: row, bottom: row, left: col, right: col }, null);

/** The sentence of a note that says so; null where none does. */
const saidIn = (note: string): string | null => note.split(/(?<=[.!?;])\s+|\n/u).map((s) => s.trim().replace(/\.$/u, "")).find((s) => TYPED.test(s) && !OTHERWISE.test(s)) ?? null;

export function notesTyped({ was, now }: BookLook): Finding[] {
  if (was === null) return [];
  return [...sheetsNow(was.model, now.model)].flatMap(([old, sheet]) =>
    sheet.notes.flatMap((note) => {
      const said = saidIn(note.text);
      const from = said === null ? undefined : old.notes.find((n) => n.text === note.text);
      if (said === null || from === undefined || sheet.cells.get(note.at.row, note.at.col)?.formula == null) return [];
      const typed = old.cells.get(from.at.row, from.at.col);
      if (typed === undefined || typed.formula !== null || typed.input.kind === "empty") return [];
      const cell = a1(note.at);
      return [
        {
          key: `note typed ${cell}`,
          at: `sheet "${sheet.name}", ${cell}`,
          seen: `the note there says "${cut(said, 80)}", and the cell holds a formula now`,
          fix: "Put the typed figure back, or tell the person that the note is no longer so",
          rank: 3,
        },
      ];
    }),
  );
}
