// ao check on a sheet whose own settings a script left on the old rows and columns when it put some in: frozen panes,
// rows repeated on each page and the print area, which openpyxl's insert_rows moves none of.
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
