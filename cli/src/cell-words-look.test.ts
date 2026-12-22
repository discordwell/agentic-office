// A table cell's [ ] gives the cell's words a typeface, a size, a colour, bold and italic, as a line's [ ] gives them to
// a paragraph's, beside the cell's fill and alignment; a word no cell takes is left out alone, and said once.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, inserted, removeCopies } from "./testing/files.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const para = (text: string): string => `<w:p><w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;
const row = (cells: readonly string[]): string =>
  `<w:tr>${cells.map((c) => `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr>${para(c)}</w:tc>`).join("")}</w:tr>`;
const TABLE = `<w:tbl><w:tblPr><w:tblW w:w="6000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>${row(["Loft", "Holds"])}${row(["North loft", "Ropes"])}${row(["South loft", "Paint"])}</w:tbl>`;

/** What the runs that hold `words` state: typeface, size in points, colour, and b or i. */
function look(file: string, words: string): string[] {
  const runs = mainXml(file).match(/<w:r>.*?<\/w:r>/gsu) ?? [];
  return runs
    .filter((r) => r.includes(`>${words}<`))
    .map((r) => {
      const of = (re: RegExp): string[] => re.exec(r)?.slice(1, 2) ?? [];
      const size = of(/<w:sz w:val="(\d+)"/u).map((n) => String(Number(n) / 2));
      const marks = ["b", "i", "u"].filter((m) => new RegExp(`<w:${m}[ /]`, "u").test(r));
      return [...of(/w:ascii="([^"]*)"/u), ...size, ...of(/<w:color w:val="(\w+)"/u), ...marks].join(" ");
    });
}

/** The lofts' table with its lines changed by `edit`, saved. */
async function saved(edit: (lines: string[]) => string[]): Promise<{ file: string; exit: number; text: string }> {
  const file = wordFile("Lofts.docx", `${para("What stands where.")}${TABLE}${para("Ask at the office.")}`);
  expect((await runAo(["open", file], {})).exit).toBe(0);
  editBody(file, edit);
  return { file, ...(await runAo(["save", file], {})) };
}
const swap =
  (from: string, to: string) =>
  (lines: string[]): string[] =>
    lines.map((l) => l.replace(from, to));

describe("the look a cell's [ ] gives its words", () => {
  it("is written in each cell of a new table", async () => {
    const out = await saved(
      inserted("Ask at the office.", "| [Georgia 21 pt] Nets | [Georgia 21 pt bold] Sails |", "| Two | [bold] Four |"),
    );
    expect({
      exit: out.exit,
      looks: ["Nets", "Sails", "Two", "Four"].map((w) => look(out.file, w)[0]),
    }).toEqual({ exit: 0, looks: ["Georgia 21", "Georgia 21 b", "", "b"] });
  });

  it.each([
    ["Georgia 21 pt", "Georgia 21"],
    ["Georgia 21 pt bold", "Georgia 21 b"],
    ["bold Georgia 21 pt", "Georgia 21 b"],
    ["Georgia, 21 pt, bold", "Georgia 21 b"],
    ["bold · colour 884400", "884400 b"],
    ["italic", "i"],
    ["14 pt", "14"],
  ])("[%s] is that of an old cell's words, a new row's and a line's", async (word, want) => {
    const out = await saved((lines) =>
      inserted("South loft", `| [${word}] Net loft | Nets |`)(
        swap("What stands", `[${word}] What stands`)(swap("North loft", `[${word}] North loft`)(lines)),
      ),
    );
    expect({
      exit: out.exit,
      cell: look(out.file, "North loft"),
      row: look(out.file, "Net loft"),
      line: look(out.file, "What stands where."),
      beside: look(out.file, "Ropes"),
    }).toEqual({ exit: 0, cell: [want], row: [want], line: [want], beside: [""] });
  });

  it("stands beside the cell's fill and its alignment, in one [ ] or in two", async () => {
    const out = await saved((lines) =>
      swap("South loft", "[shaded DDE6F0] [italic] South loft")(
        swap("North loft", "[shaded DDE6F0 · Georgia 14 pt bold · centered] North loft")(lines),
      ),
    );
    const xml = mainXml(out.file);
    expect({
      exit: out.exit,
      looks: [look(out.file, "North loft"), look(out.file, "South loft")],
      fills: xml.match(/w:fill="DDE6F0"/gu)?.length,
      centred: xml.match(/<w:jc w:val="center"\/>/gu)?.length,
    }).toEqual({ exit: 0, looks: [["Georgia 14 b"], ["i"]], fills: 2, centred: 1 });
  });

  it("gives way to a look some of the words say themselves, and is that of each of the cell's paragraphs", async () => {
    const out = await saved(
      swap("North loft", "[Georgia 14 pt] North [loft]{colour 884400 · 10 pt} ¶ and *stairs*"),
    );
    expect({
      exit: out.exit,
      looks: ["North ", "loft", "and ", "stairs"].map((w) => look(out.file, w)[0]),
    }).toEqual({ exit: 0, looks: ["Georgia 14", "Georgia 10 884400", "Georgia 14", "Georgia 14 i"] });
  });
});

describe("a word of a cell's [ ] that no cell takes", () => {
  it("is left out of rows that are written, and said once for all of them", async () => {
    const out = await saved((lines) =>
      swap("South loft", "[keep with next · bold] South loft")(
        swap("North loft", "[keep with next · bold] North loft")(lines),
      ),
    );
    expect({
      said: out.text.match(/takes no \[keep with next\]/gu)?.length,
      lines: /^- body\.md lines \d+ to \d+: /mu.test(out.text),
      looks: [look(out.file, "North loft"), look(out.file, "South loft")],
      shown: bodyLines(out.file).some((l) => l.includes("keep with next")),
    }).toEqual({ said: 1, lines: true, looks: [["b"], ["b"]], shown: false });
  });
});
