// A column of groups, each with its own total, filled in by a save as the column beside it is built: the last group's
// total covers its group's rows, and the rows above it hold the other groups and their totals, which a total over them
// all would count twice. The receipt calls no such total unlike its column; it said it covers too few rows. A total
// over part of plain rows is still called so.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { COMMAND_ENV, savedByCommand } from "./testing/command.ts";
import { removeCopies } from "./testing/files.ts";

afterEach(removeCopies);

/**
 * Sheet "Kegs": fruit, then kegs pressed this year in B, empty, and last year in C, in two groups, each with a total
 * row under it; the last group's total row ends the block.
 */
function kegs(): XSheet {
  const s = new XSheet("Kegs");
  s.line(1, 1, [{ v: "Fruit" }, { v: "Pressed" }, { v: "Stored" }]);
  s.line(2, 1, [{ v: "Early" }]);
  s.line(3, 1, [{ v: "Bullace" }, null, { v: 4 }]);
  s.line(4, 1, [{ v: "Sorb" }, null, { v: 2 }]);
  s.line(5, 1, [{ v: "Early total" }, null, { f: "SUM(C3:C4)", v: 6 }]);
  s.line(6, 1, [{ v: "Late" }]);
  s.line(7, 1, [{ v: "Cornel" }, null, { v: 3 }]);
  s.line(8, 1, [{ v: "Loquat" }, null, { v: 5 }]);
  s.line(9, 1, [{ v: "Jujube" }, null, { v: 1 }]);
  s.line(10, 1, [{ v: "Late total" }, null, { f: "SUM(C7:C9)", v: 9 }]);
  return s;
}

/** Sheet "Kegs" of plain rows: fruit and kegs, rows 2 to 5, and a total row under them that ao's save writes. */
function plain(): XSheet {
  const s = new XSheet("Kegs");
  s.line(1, 1, [{ v: "Fruit" }, { v: "Stored" }]);
  const rows: [string, number][] = [
    ["Bullace", 4],
    ["Sorb", 2],
    ["Cornel", 3],
    ["Loquat", 5],
  ];
  rows.forEach(([fruit, n], k) => s.line(k + 2, 1, [{ v: fruit }, { v: n }]));
  s.line(6, 1, [{ v: "Total" }, { f: "SUM(B2:B5)", v: 14 }]);
  return s;
}

/** The workbook opened, its sheet file's lines changed as `edits` says, saved: the receipt. */
async function saved(file: string, edits: Record<string, string>): Promise<string> {
  await runAo(["open", file], COMMAND_ENV);
  const sheet = join(`${file}.ao`, "sheets", "Kegs.md");
  let text = readFileSync(sheet, "utf8");
  for (const [from, to] of Object.entries(edits)) {
    expect(text).toContain(from);
    text = text.replace(from, to);
  }
  writeFileSync(sheet, text);
  return (await savedByCommand(file)).text;
}

describe("a group's total in a column of groups", () => {
  it("built as the column beside it is, is not called unlike its column", async () => {
    const receipt = await saved(bookFile("Kegs.xlsx", [kegs()]), {
      "3 | Bullace |  | 4\n": "3 | Bullace | 5 | 4\n",
      "4 | Sorb |  | 2\n": "4 | Sorb | 1 | 2\n",
      "5 | Early total |  | =SUM(C3:C4) → 6\n": "5 | Early total | =SUM(B3:B4) | =SUM(C3:C4) → 6\n",
      "7 | Cornel |  | 3\n": "7 | Cornel | 2 | 3\n",
      "8 | Loquat |  | 5\n": "8 | Loquat | 6 | 5\n",
      "9 | Jujube |  | 1\n": "9 | Jujube | 2 | 1\n",
      "10 | Late total |  | =SUM(C7:C9) → 9\n": "10 | Late total | =SUM(B7:B9) | =SUM(C7:C9) → 9\n",
    });
    expect(receipt).toContain("B10 (empty) → =SUM(B7:B9)");
    expect(receipt).not.toContain("B10 covers");
  });

  it("over part of plain rows is still called so", async () => {
    const receipt = await saved(bookFile("Kegs.xlsx", [plain()]), {
      "6 | Total | =SUM(B2:B5) → 14\n": "6 | Total | =SUM(B2:B4)\n",
    });
    expect(receipt).toContain("B6 covers B2:B4, not B2:B5");
  });
});
