// A row inserted into a list, and the row it pushes down written again: by the number the folder shows, as the guide
// has it, or by the number the insert gives it. Either way the new row, the pushed-down row and the rows under it hold
// what their lines say, each once. Where two lines name one cell and their words do not tell which row each is, nothing
// of that row is written, no row loses a value, and the receipt gives the lines to write. Every value is read from the
// saved file.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";
import { modelOf } from "@agentic-office/service/folder/xlsx";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };

const CHORES: [string, number][] = [
  ["Dig beds", 2],
  ["Lay paths", 3],
  ["Plant hedge", 4],
];

/** Sheet "Tilth", a list with no header row: a number kept as text, a chore and its days in rows 5 to 7, their sum above,
 * and under them the chore numbered 3 looked up. */
function tilth(): XSheet {
  const s = new XSheet("Tilth");
  s.line(1, 1, [{ v: "Yard chores" }]);
  s.line(3, 1, [{ v: "Days in all" }, { f: "SUM(C5:C9)", v: 9 }]);
  CHORES.forEach(([chore, days], k) => s.line(5 + k, 1, [{ v: `${k + 1}` }, { v: chore }, { v: days }]));
  s.line(9, 1, [{ v: "Finish with" }, { f: 'INDEX(B5:B7,MATCH("3",A5:A7,0))', v: "Plant hedge" }]);
  return s;
}

/** Sheet "Tilth", the list with its sum right under it, in row 8, and the sum by two in row 10. */
function summed(): XSheet {
  const s = new XSheet("Tilth");
  s.line(1, 1, [{ v: "Yard chores" }]);
  CHORES.forEach(([chore, days], k) => s.line(5 + k, 1, [{ v: `Chore ${k + 1}` }, { v: chore }, { v: days }]));
  s.line(8, 1, [{ v: "All days" }, null, { f: "SUM(C5:C7)", v: 9 }]);
  s.line(10, 1, [{ v: "Per pair" }, null, { f: "C8/2", v: 4.5 }]);
  return s;
}

/** Sheet "Tilth" as a table: a header, a chore a row with its cost, and a total row. */
function table(): XSheet {
  const s = new XSheet("Tilth");
  s.line(1, 1, ["Chore", "What", "Days", "Cost"].map((v) => ({ v, s: { font: { bold: true } } })));
  CHORES.forEach(([chore, days], k) =>
    s.line(2 + k, 1, [{ v: `Chore ${k + 1}` }, { v: chore }, { v: days }, { f: `C${2 + k}*50`, v: days * 50 }]),
  );
  s.line(5, 1, [{ v: "Total" }, null, { f: "SUM(C2:C4)", v: 9 }, { f: "SUM(D2:D4)", v: 450 }]);
  return s;
}

/** Each row of the saved sheet from row `from`: its number and its cells, a formula as stored with its value. */
function rowsOf(file: string, from: number): string[] {
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  const s = m.model.sheets[0];
  return (s?.cells.rowNumbers() ?? [])
    .filter((row) => row >= from)
    .map((row) => {
      const cells = [...(s?.cells.row(row) ?? [])].map((c) => {
        const v = c.cached;
        const shown = v?.kind === "number" ? String(v.n) : v?.kind === "text" ? v.s : "";
        return c.formula === null ? shown : `=${c.formula.stored} → ${shown}`;
      });
      return `${row}: ${cells.join(" | ")}`;
    });
}

const sheetOf = (file: string): string => join(`${file}.ao`, "sheets/Tilth.md");

/** The book opened, each pair's first text, lines of its sheet's file, replaced by the second, and saved. */
async function saved(
  sheet: XSheet,
  ...edits: readonly (readonly [readonly string[], readonly string[]])[]
): Promise<{ file: string; exit: number; text: string }> {
  const file = bookFile("Tilth.xlsx", [sheet]);
  await runAo(["open", file], NO_RENDERER);
  return { file, ...(await again(file, ...edits)) };
}

async function again(
  file: string,
  ...edits: readonly (readonly [readonly string[], readonly string[]])[]
): Promise<{ exit: number; text: string }> {
  let text = readFileSync(sheetOf(file), "utf8");
  for (const [was, now] of edits) {
    expect(text).toContain(`${was.join("\n")}\n`);
    text = text.replace(`${was.join("\n")}\n`, `${now.join("\n")}\n`);
  }
  writeFileSync(sheetOf(file), text);
  const r = await runAo(["save", file], NO_RENDERER);
  return { exit: r.exit, text: r.text };
}

const PATHS = ["A6: '2", "B6: Lay paths", "C6: 3"];
const HEDGE = ["A7: '3", "B7: Plant hedge", "C7: 4"];
const TOOLS = ["insert 1 row after 5", "A6: '2", "B6: Buy tools", "C6: 1"];
const ENDS = ["A9: Finish with", 'B9: =INDEX(B5:B7,MATCH("3",A5:A7,0)) → Plant hedge'];

/** The list with the new row and every chore under it numbered one more. */
const RENUMBERED = [
  "3: Days in all | =SUM(C5:C10) → 10",
  "5: 1 | Dig beds | 2",
  "6: 2 | Buy tools | 1",
  "7: 3 | Lay paths | 3",
  "8: 4 | Plant hedge | 4",
];

describe("a row pushed down by a row inserted above it, its own number in the list changed", () => {
  it("is written under the new row by the number the folder shows", async () => {
    const r = await saved(tilth(), [
      [...PATHS, ...HEDGE],
      [...TOOLS, "A6: '3", ...PATHS.slice(1), "A7: '4", ...HEDGE.slice(1)],
    ]);
    expect(rowsOf(r.file, 3).slice(0, 5)).toEqual(RENUMBERED);
    expect(r.exit).toBe(0);
  });

  it("is read as that row by the number the insert gives it, above the folder's own line of that number", async () => {
    const r = await saved(tilth(), [PATHS, [...TOOLS, "A7: '3", "B7: Lay paths", "C7: 3"]]);
    expect(rowsOf(r.file, 5).slice(0, 4)).toEqual([
      "5: 1 | Dig beds | 2",
      "6: 2 | Buy tools | 1",
      "7: 3 | Lay paths | 3",
      "8: 3 | Plant hedge | 4",
    ]);
    expect(r.exit).toBe(0);
    expect(r.text).toContain("A7: '3 to C7: 3, are read as row 6's lines, which this save moves to 7");
  });

  it("is read so with every row under it and the sum above them in the insert's numbers", async () => {
    const r = await saved(
      tilth(),
      [["B3: =SUM(C5:C9) → 9"], ["B3: =SUM(C5:C10)"]],
      [
        [...PATHS, ...HEDGE],
        [...TOOLS, "A7: '3", "B7: Lay paths", "C7: 3", "A8: '4", "B8: Plant hedge", "C8: 4"],
      ],
      [ENDS, ["A10: Finish with", 'B10: =INDEX(B5:B8,MATCH("4",A5:A8,0))']],
    );
    expect(rowsOf(r.file, 3)).toEqual([
      ...RENUMBERED,
      '10: Finish with | =INDEX(B5:B8,MATCH("4",A5:A8,0)) → Plant hedge',
    ]);
    expect(r.exit).toBe(0);
  });

  it("is read so under two inserts, the second insert line numbered as the first leaves its row", async () => {
    const gravel = ["insert 1 row after 7", "A8: '4", "B8: Order gravel", "C8: 1"];
    const r = await saved(
      tilth(),
      [
        [...PATHS, ...HEDGE],
        [...TOOLS, "A7: '3", "B7: Lay paths", "C7: 3", ...gravel, "A9: '5", "B9: Plant hedge", "C9: 4"],
      ],
      [ENDS, ["A11: Finish with", 'B11: =INDEX(B5:B9,MATCH("5",A5:A9,0))']],
    );
    expect(rowsOf(r.file, 5)).toEqual([
      "5: 1 | Dig beds | 2",
      "6: 2 | Buy tools | 1",
      "7: 3 | Lay paths | 3",
      "8: 4 | Order gravel | 1",
      "9: 5 | Plant hedge | 4",
      '11: Finish with | =INDEX(B5:B9,MATCH("5",A5:A9,0)) → Plant hedge',
    ]);
    expect(r.exit).toBe(0);
  });

  it("is read so in a table's row lines, whose rows stay and move down", async () => {
    const r = await saved(table(), [
      [
        "3 | Chore 2 | Lay paths | 3 | → 150",
        "4 | Chore 3 | Plant hedge | 4 | → 200",
        "5 | Total |  | =SUM(C2:C4) → 9 | =SUM(D2:D4) → 450",
      ],
      [
        "insert 1 row after 2",
        "3 | Chore 2 | Buy tools | 1 |",
        "4 | Chore 3 | Lay paths | 3 | =C4*50",
        "5 | Chore 4 | Plant hedge | 4 | =C5*50",
        "6 | Total |  | =SUM(C2:C5) | =SUM(D2:D5)",
      ],
    ]);
    expect(rowsOf(r.file, 2)).toEqual([
      "2: Chore 1 | Dig beds | 2 | =C2*50 → 100",
      "3: Chore 2 | Buy tools | 1 | =C3*50 → 50",
      "4: Chore 3 | Lay paths | 3 | =C4*50 → 150",
      "5: Chore 4 | Plant hedge | 4 | =C5*50 → 200",
      "6: Total | =SUM(C2:C5) → 10 | =SUM(D2:D5) → 500",
    ]);
    expect(r.exit).toBe(0);
    expect(r.text).not.toContain("deleted");
  });
});

describe("a new row's lines under an insert line at the end of the file", () => {
  it("fill the new row, the list's own lines left as they were", async () => {
    const r = await saved(tilth(), [ENDS, [...ENDS, ...TOOLS]]);
    expect(rowsOf(r.file, 5).slice(0, 4)).toEqual([
      "5: 1 | Dig beds | 2",
      "6: 2 | Buy tools | 1",
      "7: 2 | Lay paths | 3",
      "8: 3 | Plant hedge | 4",
    ]);
    expect(r.exit).toBe(0);
  });
});

describe("two lines for one cell under an insert whose words do not tell the rows apart", () => {
  const STONE = ["A7: '3", "B7: Lay stone paths", "C7: 5"];
  const TOOLS_X = ["insert 1 row after 5", "A6: x", "B6: Buy tools", "C6: 1"];

  it("write nothing of that row, keep both rows' values, and the receipt's lines store what was meant", async () => {
    const r = await saved(tilth(), [PATHS, [...TOOLS_X, ...STONE]]);
    expect(rowsOf(r.file, 5).slice(0, 4)).toEqual([
      "5: 1 | Dig beds | 2",
      "6: x | Buy tools | 1",
      "7: 2 | Lay paths | 3",
      "8: 3 | Plant hedge | 4",
    ]);
    expect(r.exit).toBe(1);
    expect(r.text).toContain("row 7 is named twice");
    expect(r.text).toContain("row 6, which no line names, keeps what it holds");
    expect(r.text).toContain("`A7: '3`, `B7: Lay stone paths`, `C7: 5` for the row that was 6");
    expect(r.text).toContain("`A8: '3`, `B8: Lay stone paths`, `C8: 5` for the row that was 7");
    const followed = await again(r.file, [["A7: '2", "B7: Lay paths", "C7: 3"], STONE]);
    expect(followed.exit).toBe(0);
    expect(rowsOf(r.file, 7)[0]).toBe("7: 3 | Lay stone paths | 5");
  });
});

describe("a sum written to end on the new row, right under its last row", () => {
  const LAWN = ["insert 1 row after 7", "A8: Chore 4", "B8: Sow lawn", "C8: 5"];
  const C7 = ["C7: 4"];

  it("takes in the new row and no other, under the list by its new number", async () => {
    const r = await saved(
      summed(),
      [C7, [...C7, ...LAWN]],
      [["A8: All days", "C8: =SUM(C5:C7) → 9"], ["A9: All days", "C9: =SUM(C5:C8)"]],
      [["A10: Per pair", "C10: =C8/2 → 4.5"], ["A11: Per pair", "C11: =C9/2"]],
    );
    expect(rowsOf(r.file, 8)).toEqual([
      "8: Chore 4 | Sow lawn | 5",
      "9: All days | =SUM(C5:C8) → 14",
      "11: Per pair | =C9/2 → 7",
    ]);
    expect(r.exit).toBe(0);
    expect(r.text).not.toContain("in no total");
  });

  it("does so by the number the folder shows", async () => {
    const r = await saved(
      summed(),
      [C7, [...C7, ...LAWN]],
      [["C8: =SUM(C5:C7) → 9"], ["C8: =SUM(C5:C8)"]],
    );
    expect(rowsOf(r.file, 9)).toEqual(["9: All days | =SUM(C5:C8) → 14", "11: Per pair | =C9/2 → 7"]);
    expect(r.exit).toBe(0);
  });
});
