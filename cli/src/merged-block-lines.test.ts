// A save's receipt says each block of cells merged down a column once, by the rows it covers: their count and the
// first cell of its first and last row, not a line for each row merged into the cell above.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, removeCopies } from "./testing/files.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const cell = (text: string, props = ""): string =>
  `<w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/>${props}</w:tcPr><w:p>${text === "" ? "" : `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`}</w:p></w:tc>`;
const row = (...cells: string[]): string => `<w:tr>${cells.join("")}</w:tr>`;
const GRID_COLS = '<w:gridCol w:w="2000"/>'.repeat(3);
const table = (rows: readonly string[]): string =>
  `<w:tbl><w:tblPr><w:tblW w:w="6000" w:type="dxa"/></w:tblPr><w:tblGrid>${GRID_COLS}</w:tblGrid>${rows.join("")}</w:tbl><w:p/>`;

/** Half hours from 13:00, `n` of them. */
const times = (n: number): string[] =>
  Array.from({ length: n }, (_, i) => `${13 + Math.floor(i / 2)}:${i % 2 === 0 ? "00" : "30"}`);

/** A room grid, a row per half hour from 13:00: a booking in the second column over its 13:00 and 13:30 rows. */
const GRID = `<w:p><w:r><w:t>Wexmoor rooms</w:t></w:r></w:p>${table([
  row(cell("hour"), cell("upper room"), cell("lower room")),
  ...times(12).map((t, i) =>
    row(
      cell(t),
      i === 0
        ? cell("Quoit club", '<w:vMerge w:val="restart"/>')
        : i === 1
          ? cell("", "<w:vMerge/>")
          : cell(""),
      cell(""),
    ),
  ),
])}`;

/** Each row line whose first cell is one of `slots`, its `column`th cell (from 1) made `words`. */
const write =
  (slots: readonly string[], column: number, words: string) =>
  (line: string): string => {
    const [head = "", ...cells] = line.split("|").map((c) => c.trim());
    if (!slots.includes(cells[0] ?? "")) return line;
    cells[column - 1] = words;
    return `${head} | ${cells.slice(0, -1).join(" | ")} |`;
  };

/** The number of each column's cells in the saved grid that continue a merge, as "column: count". */
const continuing = (file: string): string[] => {
  const tbl = mainXml(file).split("</w:tbl>")[0] ?? "";
  const counts = [0, 0, 0];
  for (const tr of tbl.split("</w:tr>"))
    tr.split("</w:tc>").forEach((tc, k) => {
      if (/<w:vMerge\/>|<w:vMerge w:val="continue"\/>/u.test(tc)) counts[k] = (counts[k] ?? 0) + 1;
    });
  return counts.map((n, k) => `${k + 1}: ${n}`);
};

describe("a save's receipt of cells merged down a column", () => {
  it("says a block lengthened once, by its rows before and after, and no line per row", async () => {
    const file = wordFile("wexmoor.docx", GRID);
    await runAo(["open", file], {});
    editBody(file, (ls) => ls.map(write(["14:00", "14:30", "15:00"], 2, "⟨merged above⟩")));
    const saved = await runAo(["save", file], {});
    expect(saved.exit, saved.text).toBe(0);
    expect(continuing(file)).toEqual(["1: 0", "2: 4", "3: 0"]);
    expect(saved.text).toContain(
      `cell 2's block now covers 5 rows, "13:00" to "15:00", where it covered 2 rows, "13:00" to "13:30"`,
    );
    expect(saved.text).not.toContain("merged into the cell above");
  });

  it("says each of three blocks drawn in one save on one line, and the receipt is not cut", async () => {
    const file = wordFile("wexmoor.docx", GRID);
    await runAo(["open", file], {});
    const all = times(12);
    editBody(file, (ls) =>
      ls
        .map(write(all.slice(2, 10), 2, "⟨merged above⟩"))
        .map(write(["13:00"], 3, "Tansy guild"))
        .map(write(all.slice(1, 6), 3, "⟨merged above⟩"))
        .map(write(["16:00"], 3, "Ottoline choir"))
        .map(write(all.slice(7, 12), 3, "⟨merged above⟩")),
    );
    const saved = await runAo(["save", file], {});
    expect(saved.exit, saved.text).toBe(0);
    expect(continuing(file)).toEqual(["1: 0", "2: 9", "3: 10"]);
    expect(saved.text).toContain(
      `cell 2's block now covers 10 rows, "13:00" to "17:30", where it covered 2 rows, "13:00" to "13:30"`,
    );
    expect(saved.text).toContain(`cell 3 is now one block that covers 6 rows, "13:00" to "15:30"`);
    expect(saved.text).toContain(`cell 3 is now one block that covers 6 rows, "16:00" to "18:30"`);
    expect(saved.text).not.toMatch(/changes? more/u);
  });

  it("says two rows of a plain table merged, and parted again, by their first cells", async () => {
    // Its count cell is already one over two rows: a table's first merge changes its ⟦table⟧ line.
    const plain = table([
      row(cell("item"), cell("note"), cell("count")),
      row(cell("Pumice stone"), cell("kept dry"), cell("4", '<w:vMerge w:val="restart"/>')),
      row(cell("Mallow tea"), cell(""), cell("", "<w:vMerge/>")),
      row(cell("Quoit rope"), cell(""), cell("2")),
    ]);
    const file = wordFile("pumice.docx", plain);
    await runAo(["open", file], {});
    editBody(file, (ls) => ls.map(write(["Mallow tea"], 2, "⟨merged above⟩")));
    const merged = await runAo(["save", file], {});
    expect(merged.exit, merged.text).toBe(0);
    expect(merged.text).toContain(`cell 2 is now one block that covers 2 rows, "Pumice stone" to "Mallow tea"`);
    editBody(file, (ls) => ls.map(write(["Mallow tea"], 2, "")));
    const parted = await runAo(["save", file], {});
    expect(parted.exit, parted.text).toBe(0);
    expect(parted.text).toContain(
      `cell 2 no longer covers 2 rows, "Pumice stone" to "Mallow tea" in one block: each row has its own`,
    );
  });
});
