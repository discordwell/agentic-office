// ao find on a Word file names every place that holds the words: each line of the folder, a text box's, a comment's
// and a tracked change's too, a picture's alt text on its line, then what no line shows (a header no page prints, a
// watermark, a field's code, another part). With no folder it reads the file itself.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies } from "./testing/files.ts";
import { boxRun } from "./testing/text-boxes.ts";
import { withComments, wordFileWithParts, type StoryPart } from "./testing/word.ts";

afterEach(removeCopies);

const run = (text: string): string => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
const para = (...runs: readonly string[]): string => `<w:p>${runs.join("")}</w:p>`;
const by = 'w:author="Ysmay Orde" w:date="2041-02-03T08:00:00Z"';
const picture =
  '<w:r><w:pict><v:shape id="Badge" style="width:20pt;height:20pt" alt="The badge of Skelby"/></w:pict></w:r>';
const mark =
  '<w:r><w:pict><v:shape id="Mark" type="#_x0000_t136" style="width:300pt;height:80pt"><v:textpath string="Skelby draft"/></v:shape></w:pict></w:r>';
const code =
  '<w:fldSimple w:instr=" DOCPROPERTY Skelby "><w:r><w:t>berths</w:t></w:r></w:fldSimple>';

const PARTS: readonly StoryPart[] = [
  { id: "rIdA", file: "header1.xml", kind: "header", blocks: para(run("Slipway guide"), mark) },
  { id: "rIdB", file: "header2.xml", kind: "header", blocks: para(run("Skelby, first page")) },
];
const SECTION =
  '<w:sectPr><w:headerReference w:type="default" r:id="rIdA"/><w:headerReference w:type="first" r:id="rIdB"/><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr>';

function guide(): string {
  const file = wordFileWithParts(
    "Slipway guide.docx",
    [
      para(boxRun(para(run("Skelby Boat Club")))),
      para(
        '<w:commentRangeStart w:id="1"/>',
        run("The slipway opens in April."),
        '<w:commentRangeEnd w:id="1"/><w:r><w:commentReference w:id="1"/></w:r>',
        picture,
      ),
      para(
        run("Tides are posted"),
        `<w:del w:id="7" ${by}><w:r><w:delText xml:space="preserve"> by Skelby</w:delText></w:r></w:del>`,
        run(" weekly, "),
        code,
      ),
      SECTION,
    ].join(""),
    PARTS,
    { title: "Skelby slipway guide", props: { author: "Wrenna" } },
  );
  withComments(
    file,
    `<w:comment w:id="1" ${by} w:initials="YO"><w:p><w:r><w:t>Does Skelby agree?</w:t></w:r></w:p></w:comment>`,
  );
  return file;
}

const find = async (file: string, words: string): Promise<string[]> => {
  const said = await runAo(["find", file, ...words.split(" ")], {});
  expect(said.exit, said.text).toBe(0);
  return said.text.split("\n");
};
const UNSHOWN = [
  `- a field's code (word/document.xml): "DOCPROPERTY Skelby"`,
  `- the words of WordArt or a watermark (word/header1.xml): "Skelby draft"`,
  `- a header or footer no page prints (word/header2.xml): "Skelby, first page"`,
];

describe("ao find on a Word file", () => {
  it("names each line of the folder that holds the words, then each place no line shows", async () => {
    const file = guide();
    expect((await runAo(["open", file], {})).exit).toBe(0);
    const lines = await find(file, "skelby");
    expect(lines[0]).toBe('"skelby" in Slipway guide.docx: 8 places');
    const shown = lines.slice(1, 6).map((l) => l.replace(/ \{[0-9a-z]{6}\}/gu, ""));
    expect(shown).toEqual([
      expect.stringMatching(/^- body\.md line 1: ⟦text box: "Skelby Boat Club"/u),
      '- body.md line 2: The slipway opens in April.⟦picture, alt text "The badge of Skelby"⟧',
      expect.stringMatching(/^- body\.md line \d+: .*Does Skelby agree\?/u),
      expect.stringMatching(/^- body\.md line \d+: .*by Skelby/u),
      expect.stringMatching(/^- styles\.md line \d+: .*Skelby slipway guide/u),
    ]);
    expect(lines.slice(6)).toEqual(UNSHOWN);
  });

  it("reads the file itself with no folder, its deleted words, comments, authors and title too", async () => {
    const file = guide();
    const lines = await find(file, "Skelby");
    expect(lines).toEqual([
      '"Skelby" in Slipway guide.docx: 7 places',
      '- the body (word/document.xml): "Skelby Boat Club"; "The slipway opens in April.⟦picture, alt text \\"The badge of Skelby\\"⟧"',
      '- a comment (word/comments.xml): "Does Skelby agree?"',
      '- words a tracked change deletes (word/document.xml): "by Skelby"',
      ...UNSHOWN,
      '- docProps/core.xml, not in the folder: "Skelby slipway guide"',
      expect.stringContaining("Slipway guide.docx has no folder"),
    ]);
    expect((await find(file, "Ysmay Orde")).slice(1, 3)).toEqual([
      '- the author of a change or a comment (word/document.xml): "Ysmay Orde"',
      '- the author of a change or a comment (word/comments.xml): "Ysmay Orde"',
    ]);
  });

  it("finds words with an ampersand in each paragraph no page prints, one after the other", async () => {
    const lines = ["Berths &amp; moorings", "Ropes &amp; chains"].map((t) => para(run(t))).join("");
    const file = wordFileWithParts("Berths.docx", `${para(run("Tides are posted weekly."))}${SECTION}`, [PARTS[0]!, { id: "rIdB", file: "header2.xml", kind: "header", blocks: lines }]);
    for (const words of ["Berths & moorings", "Ropes & chains"]) expect((await find(file, words))[1]).toBe(`- a header or footer no page prints (word/header2.xml): "${words}"`);
  });

  it("says words the file does not hold are nowhere in it", async () => {
    const file = guide();
    expect((await runAo(["open", file], {})).exit).toBe(0);
    expect((await find(file, "Dunmarrow"))[0]).toMatch(
      /^"Dunmarrow" is nowhere in Slipway guide\.docx: /u,
    );
  });

  it("says which files it searches when given another", async () => {
    const said = await runAo(["find", "berths.xlsx", "Skelby"], {});
    expect(said).toEqual({
      exit: 2,
      text: "ao find: it searches a Word file (.docx) or a deck (.pptx), and berths.xlsx is neither",
    });
  });
});
