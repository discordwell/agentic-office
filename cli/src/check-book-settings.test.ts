// ao check on a sheet whose own settings a script left on the old rows and columns when it put some in: frozen panes,
// rows repeated on each page and the print area, which openpyxl's insert_rows moves none of; and a filter that leaves out a
// column put beside it.
import { afterEach, describe, expect, it } from "vitest";
import { writeXlsx, XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

interface Settings {
  readonly frozen: number;
  readonly repeated: string;
  readonly printed: string;
}
/** A list of eight looms from row `over` + 1 on, a title over it where `over` is more than 0, `more` looms under it, and a column before it where `beside` is 1. */
function looms({ frozen, repeated, printed }: Settings, over = 0, more = 0, beside = 0): string {
  const s = new XSheet("Looms");
  s.cols.push({ min: 1, max: 4, width: 14 });
  if (over > 0) s.put(1, 1, { v: "Looms at work" });
  const lead = beside === 0 ? [] : [{ v: "No." }];
  s.line(over + 1, 1, [...lead, { v: "Loom" }, { v: "Weaver" }, { v: "Ells" }]);
  for (let k = 2; k <= 9 + more; k++) s.line(over + k, 1, [...(beside === 0 ? [] : [{ v: k - 1 }]), { v: `Loom ${k}` }, { v: `Weaver ${k}` }, { v: k * 3 }]);
  s.freeze = { rows: frozen, cols: 0 };
  const names = [
    { name: "_xlnm.Print_Titles", formula: `Looms!${repeated}`, local: 0 },
    { name: "_xlnm.Print_Area", formula: `Looms!${printed}`, local: 0 },
  ];
  return written("Looms.xlsx", writeXlsx({ title: "Looms", sheets: [s], names, date1904: false }));
}
const WAS: Settings = { frozen: 1, repeated: "$1:$1", printed: "$A$1:$C$9" };

async function said(now: string): Promise<string> {
  const { text } = await runAo(["check", now, "--against", looms(WAS)], { PATH: "" });
  return text.split("\n").filter((l) => l.startsWith("- ")).join("\n");
}

describe("the settings of a sheet that rows or columns went into", () => {
  it.each<[string, [number, number, number], string[]]>([
    ["a title put in over the list", [2, 0, 0], ["its panes keep row 1 in view, and what stood in row 1 is in 3 now", "each page repeats row 1, and what stood there is in row 3 now", "so rows 10 to 11 do not print", 'freeze_panes = "A4", print_title_rows = "3:3", print_area = "A1:C11"']],
    ["rows written on under the list", [0, 2, 0], ["its print area is still A1:C9, so rows 10 to 11 do not print", 'print_area = "A1:C11"']],
    ["a column put in before it", [0, 0, 1], ["so column D does not print", 'print_area = "A1:D9"']],
  ])("are named where they stayed behind %s", async (_, went, parts) => {
    const text = await said(looms(WAS, ...went));
    expect(text.split("\n")).toHaveLength(1);
    for (const part of parts) expect(text).toContain(part);
  });

  it("are not named where they went with their cells", async () => {
    expect(await said(looms({ frozen: 3, repeated: "$3:$3", printed: "$A$1:$C$11" }, 2))).toBe("");
  });
});

interface Column {
  readonly head: string;
  /** Filled in one row of so many. */
  readonly every?: number;
  readonly hidden?: boolean;
}
type Under = readonly (string | number)[];
/** The looms in rows 2 to 13 with the columns given from column A on, each cell of one by its heading and its row, one with no heading empty; the rows given under them, and the filter. */
function filtered(filter: string, columns: readonly (string | Column)[], under: readonly Under[] = []): string {
  const s = new XSheet("Looms");
  columns.forEach((c, k) => {
    const { head, every = 1, hidden = false }: Column = typeof c === "string" ? { head: c } : c;
    s.cols.push({ min: k + 1, max: k + 1, width: 14, hidden });
    if (head === "") return;
    s.put(1, k + 1, { v: head });
    for (let row = 2; row <= 13; row++) if (row % every === 0) s.put(row, k + 1, { v: head === "Loom" ? `Loom ${row}` : row * 7 + head.charCodeAt(0) });
  });
  under.forEach((cells, k) => s.line(14 + k, 1, cells.map((v) => ({ v }))));
  s.autoFilter = filter;
  return written("Looms.xlsx", writeXlsx({ title: "Looms", sheets: [s], names: [], date1904: false }));
}

describe("a sheet's filter, where a change put a column beside it", () => {
  const COLS = ["Loom", "Ells", "Hours"];
  const lines = async (now: string, was = filtered("A1:C13", COLS)): Promise<string[]> => (await runAo(["check", now, "--against", was], { PATH: "" })).text.split("\n").filter((l) => l.includes("filter"));

  it("is named with the range that takes the new column in", async () => {
    expect(await lines(filtered("A1:C13", [...COLS, "Rests"]))).toEqual([
      '- sheet "Looms": its filter still ends at column C, so column D beside it has no arrow and is left out of it. Filter A1:D13 (openpyxl: auto_filter.ref = "A1:D13").',
    ]);
    expect(await lines(filtered("A1:C13", ["Loom", "Rests", "Ells", "Hours"]))).toEqual([expect.stringContaining('so column D beside it has no arrow and is left out of it. Filter A1:D13')]);
  });

  it("is named with a column put in before it where that is of the list, and with no range where nothing tells", async () => {
    const [stood, before] = ["its filter's buttons stand on A1:C1, and the headings they stood on are B1:D1 now", ["No.", ...COLS]];
    const now = filtered("A1:C13", before);
    expect(await lines(now)).toEqual([`- sheet "Looms": ${stood}, beside the new column A of the list. Filter A1:D13 (openpyxl: auto_filter.ref = "A1:D13").`]);
    expect(await lines(filtered("A1:D13", before))).toEqual([]);
    expect(await lines(filtered("A1:C13", ["", ...COLS]))).toEqual([`- sheet "Looms": ${stood}. Filter B1:D13 (openpyxl: auto_filter.ref = "B1:D13").`]);
    expect(await lines(filtered("A1:C13", [{ head: "No.", every: 5 }, ...COLS]))).toEqual([`- sheet "Looms": ${stood}. Set the filter anew over the list's headings in row 1, with column A where that is of the list.`]);
  });

  it("is named with the rows that go on under it as far as those of the list go, and with no last row where nothing tells", async () => {
    const [now, more, total] = [[...COLS, "Rests"], [["Loom 14", 40, 41, 42], ["Loom 15", 43, 44, 45]], ["Total", 900]] as const;
    const named = async (...under: readonly Under[]): Promise<string[]> => (await lines(filtered("A1:C13", now, under))).map((l) => l.split(" left out of it. ")[1] ?? l);
    expect(await named(...more)).toEqual(['Filter A1:D15 (openpyxl: auto_filter.ref = "A1:D15").']);
    expect(await named(...more, total)).toEqual(['Filter A1:D15 (openpyxl: auto_filter.ref = "A1:D15").']);
    expect(await named(total, ...more)).toEqual(['Filter A1:D13 (openpyxl: auto_filter.ref = "A1:D13").']);
    expect(await named(["Counted in the spring"])).toEqual(["Set the filter anew over the list's headings in row 1, with column D, down to the list's last row."]);
    expect(await lines(filtered("A1:C13", ["No.", ...COLS], [[14, "Loom 14", 40, 41]]))).toEqual([expect.stringContaining("beside the new column A of the list. Filter A1:D14 ")]);
    // Two looms taken out under the last one pull the total into the filter's cells.
    expect(await lines(filtered("A1:C15", now, [total]), filtered("A1:C15", COLS, [...more, total]))).toEqual([expect.stringContaining("Filter A1:D13 ")]);
    expect(await lines(filtered("A1:C13", COLS, more.map((r) => r.slice(0, 3))))).toEqual([]);
  });

  it("is not named where it takes the column in, or where the column is no part of the list, is hidden or stood there before", async () => {
    expect(await lines(filtered("A1:D13", [...COLS, "Rests"]))).toEqual([]);
    expect(await lines(filtered("A1:C13", [...COLS, { head: "Notes", every: 5 }]))).toEqual([]);
    expect(await lines(filtered("A1:C13", [...COLS, { head: "Rests", hidden: true }]))).toEqual([]);
    expect(await lines(filtered("A1:C13", [...COLS, "Rests"]), filtered("A1:C13", [...COLS, "Pauses"]))).toEqual([]);
  });
});
