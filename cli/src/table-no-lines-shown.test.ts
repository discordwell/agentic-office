// A table that draws no lines says so on its line: "[no lines] ⟦table⟧" read back as Table Grid with no word of it, as
// its style's name alone reads as its lines. The word, taken off again, gives the table lines.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies } from "./testing/files.ts";
import { mainXml, wordFile, withStyles } from "./testing/word.ts";

afterEach(removeCopies);

const p = (t: string): string => `<w:p><w:r><w:t>${t}</w:t></w:r></w:p>`;
const NIL = ["top", "left", "bottom", "right", "insideH", "insideV"]
  .map((s) => `<w:${s} w:val="nil"/>`)
  .join("");
const cell = (t: string, props = ""): string =>
  `<w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/>${props}</w:tcPr>${p(t)}</w:tc>`;
/** A file of one table in Table Grid whose own borders are off, its first cell's properties `first`. */
const bare = (first = ""): string =>
  wordFile(
    "Peg board.docx",
    `<w:tbl><w:tblPr><w:tblStyle w:val="TableGrid"/><w:tblW w:w="8000" w:type="dxa"/><w:tblBorders>${NIL}</w:tblBorders></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/><w:gridCol w:w="4000"/></w:tblGrid><w:tr>${cell("Twine", first)}${cell("Pegs")}</w:tr></w:tbl>${p("That is all.")}`,
  );

async function run(verb: string, file: string, ...flags: string[]): Promise<string> {
  const out = await runAo([verb, file, ...flags], {});
  expect(out.exit, out.text).toBe(0);
  return out.text;
}
/** The words of the table's line, and whether the file's table has borders of its own that draw. */
const words = (file: string): string[] =>
  (/^\{\w+\} \[([^\]]*)\] ⟦table/u.exec(bodyLines(file).find((l) => l.includes("⟦table")) ?? "")?.[1] ?? "").split(" · ");
const drawn = (file: string): string =>
  /<w:tblPr>[\s\S]*?(?:<w:tblPrChange|<\/w:tblPr>)/u.exec(mainXml(file))?.[0] ?? "";
const retype = (file: string, from: string | RegExp, to: string): void =>
  editBody(file, (ls) => ls.map((l) => (l.includes("⟦table") ? l.replace(from, to) : l)));

/** A file with a new table under `line`, saved. */
async function tabled(line: string, ...flags: string[]): Promise<string> {
  const file = wordFile("Peg board.docx", p("On the bench"));
  await run("open", file);
  editBody(file, (ls) =>
    ls.flatMap((l) =>
      l.endsWith("On the bench") ? [l, line, "| Twine | 12 |", "| Pegs | 30 |", "That is all."] : [l],
    ),
  );
  await run("save", file, ...flags);
  return file;
}

describe("a table's line", () => {
  for (const flags of [[], ["--track"]])
    it(`reads back the no lines a new table was given${flags.length > 0 ? ", tracked" : ""}`, async () => {
      const file = await tabled("[no lines] ⟦table⟧", ...flags);
      expect(words(file)).toContain("no lines");
      expect(await run("save", file)).not.toContain("Saved");
    });

  it("says no lines of a table the file has whose own borders are off", async () => {
    const file = bare();
    await run("open", file);
    expect(words(file)).toContain("no lines");
  });

  it("says nothing of lines where a table draws them, its own or a cell's", async () => {
    expect(words(await tabled("⟦table⟧"))).not.toContain("no lines");
    const file = bare('<w:tcBorders><w:bottom w:val="single" w:sz="4" w:color="auto"/></w:tcBorders>');
    await run("open", file);
    expect(words(file)).not.toContain("no lines");
  });

  it("gives the table its style's lines again where the word is taken off", async () => {
    const file = bare();
    await run("open", file);
    retype(file, "no lines · ", "");
    expect(await run("save", file)).toContain("table set: lines drawn");
    expect(drawn(file)).not.toContain("tblBorders");
    expect(words(file)).not.toContain("no lines");
  });

  for (const [what, line] of [
    ["the style draws none", "[Normal Table · no lines] ⟦table⟧"],
    ["the table names no style", "[no lines] ⟦table⟧"],
  ] as const)
    it(`gives light lines where the word is taken off and ${what}`, async () => {
      const file = await tabled(line);
      retype(file, /no lines(?: · )?/u, "");
      await run("save", file);
      expect(drawn(file)).toContain(
        '<w:insideH w:val="single" w:sz="4" w:space="0" w:color="BFBFBF"/>',
      );
    });

  it("keeps no lines beside a new style on it", async () => {
    const file = bare();
    withStyles(
      file,
      '<w:style w:type="table" w:customStyle="1" w:styleId="Pegs"><w:name w:val="Peg Rows"/><w:basedOn w:val="TableNormal"/><w:tblPr><w:tblBorders><w:insideH w:val="single" w:sz="8"/></w:tblBorders></w:tblPr></w:style>',
    );
    await run("open", file);
    retype(file, "[", "[Peg Rows · ");
    await run("save", file);
    expect(drawn(file)).toContain('<w:tblStyle w:val="Pegs"/>');
    expect(drawn(file)).toContain('<w:insideH w:val="nil"/>');
    expect(words(file)).toContain("no lines");
  });
});
