// ao check on a workbook whose list got lines put in while the marks of one column stayed on the rows they stood on.
import { afterEach, expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";

afterEach(removeCopies);

type Line = readonly [piece: string, crew: string, mark: string | number | null];
const CREWS = ["Upper racks", "Lower racks", "Boat shed"];
const LINES: readonly Line[] = Array.from({ length: 40 }, (_, k) => [`Net ${201 + k * 3}`, CREWS[k % 3] ?? "", k % 6 === 1 ? "Yes" : null]);
/** Three lines put in after the fifth. */
const PUT_IN: readonly Line[] = [["Net 902", "Boat shed", null], ["Net 905", "Upper racks", null], ["Net 908", "Lower racks", null]];
const grown: readonly Line[] = [...LINES.slice(0, 5), ...PUT_IN, ...LINES.slice(5)];

/** Sheet "Nets": a line a net, with whether it is to be mended, or what `mark` gives for its row. */
function book(lines: readonly Line[], mark: (row: number, line: Line) => string | number | null = (_, l) => l[2]): string {
  const s = new XSheet("Nets");
  s.cols.push({ min: 1, max: 3, width: 18 });
  s.line(1, 1, [{ v: "Net" }, { v: "Stands in" }, { v: "To mend" }]);
  for (const [k, l] of lines.entries()) {
    const m = mark(k + 2, l);
    s.line(k + 2, 1, [{ v: l[0] }, { v: l[1] }, m === null ? null : { v: m }]);
  }
  return bookFile("Nets.xlsx", [s]);
}
const stood = (row: number): string | number | null => LINES[row - 2]?.[2] ?? null;

async function findings(now: string, old: string): Promise<string[]> {
  const { text } = await runAo(["check", now, "--against", old], { PATH: "" });
  return text.split("\n").filter((l) => l.startsWith("- "));
}

it("names the lines that say now what other lines said", async () => {
  expect(await findings(book(grown, stood), book(LINES))).toEqual([
    '- sheet "Nets", C15, C21, C27 and 2 more: the rows moved and what column C held did not: 5 lines that had nothing there now say "Yes". Empty column C of the list first, then write each line\'s own value.',
  ]);
});

it("says nothing where the marks went with their lines, where a column counts the rows, or where no line was put in", async () => {
  expect(await findings(book(grown), book(LINES))).toEqual([]);
  const count = (row: number): number => row - 1;
  expect(await findings(book(grown, count), book(LINES, count))).toEqual([]);
  expect(await findings(book(LINES, (row, l) => (row === 4 ? "Yes" : l[2])), book(LINES))).toEqual([]);
});

it("says nothing of the numbers of tables that stand still while the guests move on a seat, and names words that stand at no such step", async () => {
  const guests = Array.from({ length: 28 }, (_, k): Line => [`Guest ${101 + k * 3}`, "Upper racks", null]);
  const more: readonly Line[] = [guests[0] ?? ["", "", null], ["Ines Ode", "Upper racks", null], ...guests.slice(1)];
  const table = (row: number): string | null => (row % 4 === 2 ? `Table ${(row + 2) / 4}` : null);
  expect(await findings(book(more, table), book(guests, table))).toEqual([]);
  const words = ["No nuts", "Comes late", "Brings a cot", "By the door", "No fish", "Leaves at ten"];
  const word = (row: number): string | null => words[[4, 9, 12, 17, 21, 27].indexOf(row)] ?? null;
  expect(await findings(book(more, word), book(guests, word))).toEqual([expect.stringContaining("the rows moved and what column C held did not")]);
});
