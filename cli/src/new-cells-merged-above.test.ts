// ⟨merged above⟩ typed for a cell of a new row, a new column or a new table joins it to the cell above it, new or not,
// and a cell the table has joins a new row's above it, directly and tracked, where Reject gives the table back. The
// save wrote each new one as an empty cell of its own without a word, and refused the last.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { allDecided } from "./testing/all-decided.ts";
import { bodyLines, editBody, removeCopies } from "./testing/files.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const para = (text: string): string => `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>`;
const row = (...cells: string[]): string =>
  `<w:tr>${cells.map((c) => `<w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/></w:tcPr>${para(c)}</w:tc>`).join("")}</w:tr>`;
const store = (): string =>
  wordFile(
    "Seed store.docx",
    `${para("The jars stand by shelf.")}<w:tbl><w:tblPr><w:tblW w:w="6000" w:type="dxa"/></w:tblPr><w:tblGrid>${'<w:gridCol w:w="2000"/>'.repeat(3)}</w:tblGrid>${[
      row("Shelf", "Seed", "Jars"),
      row("One", "Barley", "4"),
      row("Two", "Clover", "6"),
      row("Three", "Fennel", "2"),
    ].join("")}</w:tbl>${para("Signed by the keeper.")}`,
  );

/** Each table's rows as its cells' words, a cell that starts a merge down its column with "v", one that goes on "^". */
const grids = (file: string, how: "accept" | "reject" = "accept"): string[][] =>
  [...allDecided(file, how).matchAll(/<w:tbl>[\s\S]*?<\/w:tbl>/gu)].map((t) =>
    [...t[0].matchAll(/<w:tr\b[\s\S]*?<\/w:tr>/gu)].map((r) =>
      [...r[0].matchAll(/<w:tc>[\s\S]*?<\/w:tc>/gu)]
        .map(([c]) => {
          const merge = /<w:vMerge( w:val="restart")?\/>/u.exec(c);
          const mark = merge === null ? "" : merge[1] === undefined ? "^" : "v";
          return `${c.replace(/<[^>]+>/gu, "")}${mark}`;
        })
        .join(" | "),
    ),
  );
const WAS = ["Shelf | Seed | Jars", "One | Barley | 4", "Two | Clover | 6", "Three | Fennel | 2"];

const under = (word: string, ...lines: string[]) => (ls: string[]): string[] =>
  ls.flatMap((l) => (l.includes(word) ? [l, ...lines] : [l]));
/** The table's rows, each with one more cell. */
const column = (...cells: string[]) => (ls: string[]): string[] => {
  const at = ls.findIndex((l) => l.includes("| Shelf |"));
  return ls.map((l, k) => (k >= at && k < at + cells.length ? `${l} ${cells[k - at]} |` : l));
};

describe.each([[[] as string[]], [["--track"]]])("⟨merged above⟩ in a new cell, saved with %j", (flags) => {
  const save = async (edit: (ls: string[]) => string[]): Promise<{ file: string; text: string }> => {
    const file = store();
    expect((await runAo(["open", file], {})).exit).toBe(0);
    editBody(file, edit);
    const { exit, text } = await runAo(["save", file, ...flags], {});
    expect(exit, text).toBe(0);
    if (flags.length > 0) expect(grids(file, "reject").filter((t) => t.length > 0)).toEqual([WAS]);
    return { file, text };
  };

  it("in new rows: under a row the table has, and under a new one", async () => {
    const { file, text } = await save(
      under("Fennel", "| ⟨merged above⟩ | Millet | 5 |", "| Four | Mustard | 1 |", "| ⟨merged above⟩ | Vetch | ⟨merged above⟩ |"),
    );
    expect(grids(file)).toEqual([
      [...WAS.slice(0, 3), "Threev | Fennel | 2", "^ | Millet | 5", "Fourv | Mustard | 1v", "^ | Vetch | ^"],
    ]);
    expect(text).toContain('new row of the table: "⟨merged above⟩ | Millet | 5"');
    expect(bodyLines(file).some((l) => l.endsWith("| ⟨merged above⟩ | Vetch | ⟨merged above⟩ |"))).toBe(true);
  });

  it("in a new column", async () => {
    const { file } = await save(column("Kept by", "Maud", "⟨merged above⟩", "Ives"));
    expect(grids(file)).toEqual([
      ["Shelf | Seed | Jars | Kept by", "One | Barley | 4 | Maudv", "Two | Clover | 6 | ^", "Three | Fennel | 2 | Ives"],
    ]);
  });

  it("in a new table", async () => {
    const { file } = await save(
      under("Signed", "", "| Day | Task |", "| Monday | Sweep |", "| ⟨merged above⟩ | Dust |", "| Friday | Weigh |"),
    );
    expect(grids(file)[1]).toEqual(["Day | Task", "Mondayv | Sweep", "^ | Dust", "Friday | Weigh"]);
  });

  it("in a cell the table has under a new row, which starts the merge", async () => {
    const { file, text } = await save((ls) =>
      under("Barley", "| One, high | Millet | 5 |")(ls).map((l) => l.replace("| Two |", "| ⟨merged above⟩ |")),
    );
    expect(grids(file)).toEqual([
      ["Shelf | Seed | Jars", "One | Barley | 4", "One, highv | Millet | 5", "^ | Clover | 6", "Three | Fennel | 2"],
    ]);
    expect(text).toContain("cell 1 joins the block of the new row above it");
  });
});

it("⟨merged above⟩ in a new table's first row is refused, with why", async () => {
  const file = store();
  expect((await runAo(["open", file], {})).exit).toBe(0);
  editBody(file, under("Signed", "", "| ⟨merged above⟩ | Task |", "| Monday | Sweep |"));
  const { text } = await runAo(["save", file], {});
  expect(text).toContain("Cell 1 of this row is in the table's first row, with no cell above it to merge into.");
  expect(grids(file)).toEqual([WAS]);
});
