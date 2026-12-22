// ⟨merged⟩ typed for a cell joins it to the cell before it in its row, in a row the table has, a new row, a new column
// and a new table, and words or nothing typed where a ⟨merged⟩ stood part the cells again, directly and tracked, where
// Reject gives the row back as it was. The save refused both in a row the table had, and wrote a new row's, column's or
// table's ⟨merged⟩ as an empty cell of its own without a word.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { allDecided } from "./testing/all-decided.ts";
import { bodyLines, editBody, removeCopies } from "./testing/files.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const run = (text: string): string => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
const para = (text: string): string => `<w:p>${text === "" ? "" : run(text)}</w:p>`;
/** A cell `span` columns wide, `tcPr` more of its properties. */
const cell = (text: string, span = 1, tcPr = ""): string =>
  `<w:tc><w:tcPr><w:tcW w:w="${2000 * span}" w:type="dxa"/>${span > 1 ? `<w:gridSpan w:val="${span}"/>` : ""}${tcPr}</w:tcPr>${para(text)}</w:tc>`;
const row = (...cells: readonly string[]): string => `<w:tr>${cells.join("")}</w:tr>`;
const table = (columns: number, ...rows: readonly string[]): string =>
  `<w:tbl><w:tblPr><w:tblW w:w="${2000 * columns}" w:type="dxa"/></w:tblPr><w:tblGrid>${'<w:gridCol w:w="2000"/>'.repeat(columns)}</w:tblGrid>${rows.join("")}</w:tbl>`;

const seeds = (): string =>
  wordFile(
    "Seed store.docx",
    [
      para("The jars are weighed each week."),
      table(
        3,
        row(cell("Seed"), cell("Dry"), cell("Damp")),
        row(cell("Barley"), cell("40"), cell("7")),
        row(cell("All seeds"), cell("90"), cell("12")),
      ),
      para("The shelves are dusted by turns."),
      table(
        3,
        row(cell("Week", 1, '<w:vMerge w:val="restart"/>'), cell("Who dusts", 2)),
        row(cell("", 1, "<w:vMerge/>"), cell("Top"), cell("Foot")),
        row(cell("First"), cell("Maud"), cell("Bell")),
      ),
      para("Signed by the keeper."),
    ].join(""),
  );

/** Each table's rows as its cells' words, a cell of several columns with ">" and how many, one in a merge down "^". */
const grids = (file: string, how: "accept" | "reject" = "accept"): string[][] =>
  [...allDecided(file, how).matchAll(/<w:tbl>[\s\S]*?<\/w:tbl>/gu)].map((t) =>
    [...t[0].matchAll(/<w:tr\b[\s\S]*?<\/w:tr>/gu)].map((r) =>
      [...r[0].matchAll(/<w:tc>[\s\S]*?<\/w:tc>/gu)]
        .map(([c]) => {
          const span = /<w:gridSpan w:val="(\d+)"/u.exec(c)?.[1];
          const down = /<w:vMerge\/>/u.test(c) ? "^" : "";
          return `${c.replace(/<[^>]+>/gu, "")}${span === undefined ? "" : `>${span}`}${down}`;
        })
        .join(" | "),
    ),
  );
/** The widths of the cells of the first row that holds `word`. */
const widths = (file: string, word: string): number[] => {
  const rows = [...allDecided(file, "accept").matchAll(/<w:tr\b[\s\S]*?<\/w:tr>/gu)].map((m) => m[0]);
  const found = rows.find((r) => r.includes(word)) ?? "";
  return [...found.matchAll(/<w:tcW w:w="(\d+)"/gu)].map((m) => Number(m[1]));
};
const SEEDS = ["Seed | Dry | Damp", "Barley | 40 | 7", "All seeds | 90 | 12"];
const DUST = ["Week | Who dusts>2", "^ | Top | Foot", "First | Maud | Bell"];

/** The line that holds `word`, its cells typed so. */
const typed = (word: string, cells: string) => (ls: string[]): string[] =>
  ls.map((l) => (l.includes(`| ${word} |`) ? `${/^\{\w{6}\} /u.exec(l)?.[0] ?? ""}${cells}` : l));
const under = (word: string, ...lines: string[]) => (ls: string[]): string[] =>
  ls.flatMap((l) => (l.includes(word) ? [l, ...lines] : [l]));

async function save(edit: (ls: string[]) => string[], flags: readonly string[]) {
  const file = seeds();
  expect((await runAo(["open", file], {})).exit).toBe(0);
  editBody(file, edit);
  const { exit, text } = await runAo(["save", file, ...flags], {});
  return { file, exit, text };
}

describe.each([[[] as string[]], [["--track"]]])("cells merged across columns, saved with %j", (flags) => {
  const saved = async (edit: (ls: string[]) => string[]) => {
    const { file, exit, text } = await save(edit, flags);
    expect(exit, text).toBe(0);
    if (flags.length > 0) expect(grids(file, "reject").slice(0, 2)).toEqual([SEEDS, DUST]);
    return { file, text };
  };

  it("in a row the table has: the first cell takes in the next, whose words go and are named", async () => {
    const { file, text } = await saved(typed("All seeds", "| All seeds weighed | ⟨merged⟩ | 102 |"));
    expect(grids(file)).toEqual([[...SEEDS.slice(0, 2), "All seeds weighed>2 | 102"], DUST]);
    expect(widths(file, "All seeds")).toEqual([4000, 2000]);
    // Tracked, the row is struck and written again: cells struck in it would push it past the table's edge.
    expect(text).toContain(
      flags.length === 0
        ? 'cells 1 to 2 merged into one, "90" gone with the cells it takes in'
        : 'row written again, its cells merged: "All seeds weighed | ⟨merged⟩ | 102"',
    );
    expect(mainXml(file)).not.toContain("<w:cellDel");
    expect(bodyLines(file).some((l) => l.includes("| All seeds weighed | ⟨merged⟩ | 102 |"))).toBe(true);
  });

  it("in a row the table has: a merged cell is parted, its new cell with the words typed", async () => {
    const { file, text } = await saved(typed("Week", "| Week | Who dusts | **Who sweeps** |"));
    expect(grids(file)).toEqual([SEEDS, ["Week | Who dusts | Who sweeps", ...DUST.slice(1)]]);
    expect(widths(file, "Who sweeps")).toEqual([2000, 2000, 2000]);
    expect(text).toContain("the merged cell 2 parted into cells 2 to 3");
    expect(bodyLines(file).some((l) => l.includes("| Week | Who dusts | **Who sweeps** |"))).toBe(true);
  });

  it("in a new row, over the table and under it", async () => {
    const { file } = await saved((ls) =>
      under("| All seeds |", "| Weighed by Maud | ⟨merged⟩ | ⟨merged⟩ |")(
        ls.flatMap((l) => (l.includes("| Seed |") ? ["| Seeds of the year | ⟨merged⟩ | ⟨merged⟩ |", l] : [l])),
      ),
    );
    expect(grids(file)).toEqual([["Seeds of the year>3", ...SEEDS, "Weighed by Maud>3"], DUST]);
    expect(widths(file, "Seeds of the year")).toEqual([6000]);
  });

  it("in a new column: the cell that heads the others goes over it too", async () => {
    const { file } = await saved((ls) =>
      [["| Who dusts |", "⟨merged⟩"], ["| Top |", "Floor"], ["| Maud |", "Ives"]].reduce(
        (now, [word, last]) => now.map((l) => (l.includes(word as string) ? `${l} ${last} |` : l)),
        ls,
      ),
    );
    expect(grids(file)).toEqual([SEEDS, ["Week | Who dusts>3", "^ | Top | Foot | Floor", "First | Maud | Bell | Ives"]]);
  });

  it("in a new table", async () => {
    const { file } = await saved(
      under("Signed by the keeper.", "⟦table⟧", "| Lamps | ⟨merged⟩ | ⟨merged⟩ |", "| Porch | lit | dry |", "| Loft | ⟨merged⟩ | dark |"),
    );
    expect(grids(file).slice(0, 2)).toEqual([SEEDS, DUST]);
    expect(grids(file)[2]).toEqual(["Lamps>3", "Porch | lit | dry", "Loft>2 | dark"]);
  });

  it("in a row moved to another place of its table, which keeps them", async () => {
    const { file } = await saved((ls) => {
      const at = ls.findIndex((l) => l.includes("| First |"));
      const head = ls.findIndex((l) => l.includes("| All seeds |"));
      const wide = typed("All seeds", "| All seeds | ⟨merged⟩ | 12 |")(ls)[head] as string;
      const out = ls.filter((_, k) => k !== head).map((l) => (l.includes("| Barley |") ? [wide, l] : [l])).flat();
      expect(at).toBeGreaterThan(head);
      return out;
    });
    expect(grids(file)).toEqual([["Seed | Dry | Damp", "All seeds>2 | 12", "Barley | 40 | 7"], DUST]);
  });
});

describe("a merge across columns that cannot be written is refused with what to write", () => {
  const refused = async (edit: (ls: string[]) => string[]): Promise<string> => {
    const { file, text } = await save(edit, []);
    expect(text).toContain("Not saved");
    expect(grids(file)).toEqual([SEEDS, DUST]);
    return text;
  };

  it("in the row's first cell", async () =>
    expect(await refused(typed("All seeds", "| ⟨merged⟩ | 90 | 12 |"))).toContain("The row's first cell has no cell before it"));

  it("of a cell that is merged down its column", async () =>
    expect(await refused(typed("Week", "| Week and hands | ⟨merged⟩ | ⟨merged⟩ |"))).toContain(
      "Cell 1 of this row is in a merge down its column",
    ));

  it("a new row of one cell in a table of three names the row to write", async () => {
    const said = await refused(under("| All seeds |", "| Weighed by Maud |"));
    expect(said).toContain("This row has 1 cell and the table 3 columns");
    expect(said).toContain("write instead: | Weighed by Maud | ⟨merged⟩ | ⟨merged⟩ |");
  });
});
