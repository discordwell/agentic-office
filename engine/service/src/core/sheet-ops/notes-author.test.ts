// A note keeps its author: a write never renames other people's notes to the person writing. A note the agent adds
// takes the person's name; one it changes keeps the name it had.
import { describe, expect, test } from "vitest";
import type { OpId } from "@agentic-office/types";
import { DATA, note, parts } from "../refs/parts/parts.fixture.ts";
import { applyNotes } from "./notes.ts";

describe("note authors", () => {
  test("a changed note keeps its author, and an added one takes the person's", () => {
    const done = applyNotes(
      parts(note("C5", 4, 2)),
      [
        {
          op: {
            op: "set_notes",
            sheet: DATA,
            items: [
              {
                at: { sheet: DATA, row: 5, col: 3 },
                expect: "check this",
                text: "check this. Checked: it holds.",
              },
              { at: { sheet: DATA, row: 2, col: 2 }, text: "New figure from the March list" },
            ],
          },
          id: 1 as OpId,
          index: 0,
        },
      ],
      "Dana Okafor",
    );
    if ("reason" in done) throw new Error(done.reason.code);
    const notes = done.book.model.sheets[0]?.notes ?? [];
    const byRow = [...notes].sort((a, b) => a.at.row - b.at.row);
    expect(byRow.map((n) => [n.at.row, n.at.col, n.author])).toEqual([
      [2, 2, "Dana Okafor"],
      [5, 3, "Ann"],
    ]);
  });
});
