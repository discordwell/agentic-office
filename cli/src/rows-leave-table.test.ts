// Rows leave their table as a person splits one, joins two or carries a row over: a line typed between two rows parts
// the rows below it into a table of their own, as wide and lined as the first; a table whose own line is taken out
// right under another's rows gives that one its rows; and a row's line moved among another table's rows is a row of
// it. Directly and tracked, where Reject gives both tables back. The save refused each.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { allDecided } from "./testing/all-decided.ts";
import { editBody, removeCopies } from "./testing/files.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const LINE = '<w:insideH w:val="single" w:sz="4" w:space="0" w:color="000000"/>';
const para = (text: string): string => `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>`;
const row = (cells: readonly string[], header = false): string =>
  `<w:tr>${header ? "<w:trPr><w:tblHeader/></w:trPr>" : ""}${cells
    .map((c, k) => `<w:tc><w:tcPr><w:tcW w:w="${k === 0 ? 2000 : 4000}" w:type="dxa"/></w:tcPr>${para(c)}</w:tc>`)
    .join("")}</w:tr>`;
const table = (...rows: readonly string[]): string =>
  `<w:tbl><w:tblPr><w:tblW w:w="6000" w:type="dxa"/><w:tblBorders>${LINE}</w:tblBorders></w:tblPr><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="4000"/></w:tblGrid>${rows.join("")}</w:tbl>`;
const store = (extra = ""): string =>
  wordFile(
    "Seed store.docx",
    [
      para("The jars stand by shelf."),
      table(
        row(["Shelf", "Seed"], true),
        row(["Low", "Barley"]),
        row(["Middle", "Clover"]),
        row(["High", `Fennel${extra}`]),
      ),
      para("The bins stand by door."),
      table(row(["Bin", "Millet"]), row(["Tub", "Mustard"])),
      para("Signed by the keeper."),
    ].join(""),
  );

/** The body as its paragraphs' words and its tables, each as its rows' words, a header row with "H", and its widths. */
const body = (file: string, how: "accept" | "reject" = "accept"): (string | string[])[] =>
  [...allDecided(file, how).matchAll(/<w:tbl>[\s\S]*?<\/w:tbl>|<w:p\b[\s\S]*?<\/w:p>/gu)].flatMap(([x]): (string | string[])[] => {
    const words = (s: string): string => s.replace(/<[^>]+>/gu, "");
    if (x.startsWith("<w:p")) return words(x) === "" ? [] : [words(x)];
    const rows = [...x.matchAll(/<w:tr\b[\s\S]*?<\/w:tr>/gu)].map(([r]) => {
      const cells = [...r.matchAll(/<w:tc>[\s\S]*?<\/w:tc>/gu)].map(([c]) => words(c));
      return `${r.includes("<w:tblHeader/>") ? "H " : ""}${cells.join(" | ")}`;
    });
    const widths = [...x.matchAll(/<w:gridCol w:w="(\d+)"/gu)].map((m) => m[1]);
    return rows.length === 0 ? [] : [[...rows, widths.join(" ")]];
  });
const SEEDS = ["H Shelf | Seed", "Low | Barley", "Middle | Clover", "High | Fennel"];
const BINS = ["Bin | Millet", "Tub | Mustard"];
const WIDE = "2000 4000";
const WAS = ["The jars stand by shelf.", [...SEEDS, WIDE], "The bins stand by door.", [...BINS, WIDE], "Signed by the keeper."];

const under = (word: string, ...lines: string[]) => (ls: string[]): string[] =>
  ls.flatMap((l) => (l.includes(word) ? [l, ...lines] : [l]));
/** The line that holds `word` put under the one that holds `to`. */
const carried = (word: string, to: string) => (ls: string[]): string[] => {
  const line = ls.find((l) => l.includes(word)) as string;
  return under(to, line)(ls.filter((l) => l !== line));
};

describe.each([[[] as string[]], [["--track"]]])("rows that leave their table, saved with %j", (flags) => {
  const save = async (edit: (ls: string[]) => string[]): Promise<{ file: string; text: string }> => {
    const file = store();
    expect((await runAo(["open", file], {})).exit).toBe(0);
    editBody(file, edit);
    const { exit, text } = await runAo(["save", file, ...flags], {});
    expect(exit, text).toBe(0);
    if (flags.length > 0) expect(body(file, "reject")).toEqual(WAS);
    return { file, text };
  };

  it("a line typed between two rows parts the table there", async () => {
    const { file } = await save(under("Barley", "These two are for spring."));
    expect(body(file)).toEqual([
      WAS[0],
      [...SEEDS.slice(0, 2), WIDE],
      "These two are for spring.",
      [...SEEDS.slice(2), WIDE],
      ...WAS.slice(2),
    ]);
    // The rows that left keep the lines of the table they stood in.
    expect(allDecided(file, "accept").match(/<w:insideH [^>]*w:sz="4"/gu)).toHaveLength(3);
  });

  it("a line and a header row typed there head the second table", async () => {
    const { file } = await save(under("Barley", "These two are for spring.", "", "⟦table⟧", "| Shelf | Seed |"));
    expect(body(file).slice(1, 4)).toEqual([
      [...SEEDS.slice(0, 2), WIDE],
      "These two are for spring.",
      [SEEDS[0], ...SEEDS.slice(2), WIDE],
    ]);
  });

  it("the line between two tables and the second one's own taken out join them", async () => {
    const { file } = await save((ls) => {
      const at = ls.findIndex((l) => l.includes("The bins"));
      return ls.filter((l, k) => k !== at && !(k > at && l.includes("⟦table")));
    });
    expect(body(file)).toEqual([WAS[0], [...SEEDS, ...BINS, WIDE], WAS[4]]);
  });

  it("a row's line moved among another table's rows is a row of it", async () => {
    const { file } = await save(carried("Clover", "Millet"));
    expect(body(file)).toEqual([
      WAS[0],
      [SEEDS[0], SEEDS[1], SEEDS[3], WIDE],
      WAS[2],
      [BINS[0], SEEDS[2], BINS[1], WIDE],
      WAS[4],
    ]);
  });
});

it("a row that holds more than words stays, and a line typed over it is refused as before", async () => {
  const file = store('</w:t></w:r><w:ins w:id="9" w:author="Maud" w:date="2031-01-02T00:00:00Z"><w:r><w:t> new</w:t></w:r></w:ins><w:r><w:t>');
  expect((await runAo(["open", file], {})).exit).toBe(0);
  editBody(file, under("Barley", "These two are for spring."));
  const { text } = await runAo(["save", file], {});
  expect(text).toContain("A line cannot split a table where a row under it holds more than words (it holds a comment or a pending change)");
  expect(body(file)).toHaveLength(5);
});
