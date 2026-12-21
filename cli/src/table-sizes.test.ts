// The sizes on a Word table's line read in pt, mm, cm and in: "rows 20 pt" was refused, as it reads as a font named
// rows, and widths took only pt. A new table's widths stay as its line writes them where the same save changes the
// page: they came out wider by as much as the page's text did, while the receipt said the table took them.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, removeCopies } from "./testing/files.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const ROWS = ["| Kind | Count |", "| Twine | 12 |", "| Pegs | 30 |"];
async function save(file: string, ...flags: string[]): Promise<string> {
  const out = await runAo(["save", file, ...flags], {});
  expect(out.exit, out.text).toBe(0);
  return out.text;
}

/** A file with a new table under `line`, its last line `end` where given, saved: the file and the receipt. */
async function tabled(line: string, end?: string, ...flags: string[]) {
  const file = wordFile("Bench list.docx", "<w:p><w:r><w:t>On the bench</w:t></w:r></w:p>");
  expect((await runAo(["open", file], {})).exit).toBe(0);
  editBody(file, (ls) =>
    ls.flatMap((l) =>
      l.endsWith("On the bench")
        ? [l, line, ...ROWS, "That is all."]
        : [end !== undefined && l.includes("⟦end of the document⟧") ? end : l],
    ),
  );
  return { file, text: await save(file, ...flags) };
}
/** The table's column widths in points, as the file holds them now. */
const widths = (file: string): number[] => {
  const xml = mainXml(file).replace(/<w:tblGridChange[\s\S]*?<\/w:tblGridChange>/gu, "");
  return [...xml.matchAll(/<w:gridCol w:w="(\d+)"/gu)].map((m) => Number(m[1]) / 20);
};
/** Each row's exact height in points. */
const heights = (file: string): number[] =>
  [...mainXml(file).matchAll(/<w:trHeight w:val="(\d+)" w:hRule="exact"\/>/gu)].map(
    (m) => Number(m[1]) / 20,
  );

describe("a size on a table's line", () => {
  const HEIGHTS = [
    ["rows 26 pt", 26],
    ["rows 12 mm", 34],
    ["rows 1.2 cm", 34],
    ["rows 0.5 in", 36],
  ] as const;
  for (const [word, points] of HEIGHTS)
    it(`gives every row of a new table its height, as [${word}]`, async () => {
      const { file, text } = await tabled(`[${word}] ⟦table⟧`);
      expect(heights(file)).toEqual([points, points, points]);
      expect(text).toContain(`it took from its ⟦table⟧ line: ${word}`);
    });

  const WIDTHS = [
    ["widths 200, 50 pt", [200, 50]],
    ["widths 5, 3 cm", [141.75, 85.05]],
    ["widths 50 mm, 30 mm", [141.75, 85.05]],
    ["widths 2 in, 1.5 in", [144, 108]],
    ["widths 5 cm, 90 pt", [141.75, 90]],
  ] as const;
  for (const [word, points] of WIDTHS)
    it(`gives a new table's columns their widths, as [${word}]`, async () => {
      const { file, text } = await tabled(`[${word}] ⟦table⟧`);
      expect(widths(file)).toEqual(points);
      expect(text).toContain(`it took from its ⟦table⟧ line: ${word}`);
    });

  it("sets an old table's too, a height in points read as no font", async () => {
    const { file } = await tabled("[widths 200 pt, 50 pt] ⟦table⟧");
    editBody(file, (ls) =>
      ls.map((l) => l.replace(/widths [^·\]]*/u, "widths 5, 3 cm · rows 26 pt")),
    );
    const text = await save(file);
    expect(widths(file)).toEqual([141.75, 85.05]);
    expect(heights(file)).toEqual([26, 26, 26]);
    expect(text).not.toContain("font");
  });
});

describe("a new table in a save that changes the page", () => {
  const LETTER = "[Letter portrait · margins 72 pt] ⟦end of the document⟧";

  for (const flags of [[], ["--track"]])
    it(`has the widths its line writes${flags.length > 0 ? ", tracked" : ""}`, async () => {
      const { file, text } = await tabled("[widths 200 pt, 50 pt] ⟦table⟧", LETTER, ...flags);
      expect(mainXml(file)).toContain('<w:pgSz w:w="12240" w:h="15840"');
      expect(widths(file)).toEqual([200, 50]);
      expect(text).toContain("it took from its ⟦table⟧ line: widths 200 pt, 50 pt");
    });

  it("fills the new page's text where its line writes none", async () => {
    const { file } = await tabled("⟦table⟧", LETTER);
    expect(widths(file)).toEqual([234, 234]);
  });

  it("has the widths written for it where an old table follows the page", async () => {
    const { file } = await tabled("⟦table⟧");
    editBody(file, (ls) =>
      ls.flatMap((l) =>
        l.includes("⟦end of the document⟧")
          ? ["[widths 3 in, 1 in] ⟦table⟧", "| Kind | Count |", "| Hooks | 4 |", "Done.", LETTER]
          : [l],
      ),
    );
    await save(file);
    expect(widths(file)).toEqual([234, 234, 216, 72]);
  });
});
