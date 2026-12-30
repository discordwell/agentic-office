// ao find names every place of a Word file or a deck that holds the words: the folder's lines, then what no line shows.
import { afterEach, expect, test } from "vitest";
import { p } from "../../calls/src/testing/word-folder.ts";
import { boxRun } from "./testing/text-boxes.ts";
import { removeCopies, written } from "./testing/files.ts";
import { ao, put } from "./testing/kinds.ts";
import { withComments, wordFileWithParts, type StoryPart } from "./testing/word.ts";

afterEach(removeCopies);

const run = (text: string): string => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
const by = 'w:author="Ysmay Orde" w:date="2041-02-03T08:00:00Z"';
const PICTURE = '<w:r><w:pict><v:shape id="Badge" style="width:20pt;height:20pt" alt="The badge of Skelby"/></w:pict></w:r>';
const MARK = '<w:r><w:pict><v:shape id="Mark" type="#_x0000_t136" style="width:300pt;height:80pt"><v:textpath string="Skelby draft"/></v:shape></w:pict></w:r>';
const PARTS: readonly StoryPart[] = [
  { id: "rIdA", file: "header1.xml", kind: "header", blocks: `<w:p>${run("Slipway guide")}${MARK}</w:p>` },
  { id: "rIdB", file: "header2.xml", kind: "header", blocks: p("Skelby &amp; Marl, first page") },
];
/** The first page's header is not switched on, so no page prints it. */
const SECTION =
  '<w:sectPr><w:headerReference w:type="default" r:id="rIdA"/><w:headerReference w:type="first" r:id="rIdB"/><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr>';

test("words are found in each line of the folder and each place that no line shows, and in the file alone where it has no folder", async () => {
  const body = [
    `<w:p>${boxRun(p("Skelby Boat Club"))}</w:p>`,
    `<w:p><w:commentRangeStart w:id="1"/>${run("The slipway opens in April.")}<w:commentRangeEnd w:id="1"/><w:r><w:commentReference w:id="1"/></w:r>${PICTURE}</w:p>`,
    `<w:p>${run("Tides are posted")}<w:del w:id="7" ${by}><w:r><w:delText xml:space="preserve"> by Skelby</w:delText></w:r></w:del><w:fldSimple w:instr=" DOCPROPERTY Skelby ">${run("berths")}</w:fldSimple></w:p>`,
    SECTION,
  ].join("");
  const path = wordFileWithParts("Slipway guide.docx", body, PARTS, { title: "Skelby slipway guide" });
  withComments(path, `<w:comment w:id="1" ${by} w:initials="YO"><w:p><w:r><w:t>Does Skelby agree?</w:t></w:r></w:p></w:comment>`);
  const find = async (words: string): Promise<string[]> => {
    const said = await ao("find", path, ...words.split(" "));
    expect(said.exit, said.text).toBe(0);
    return said.text.split("\n");
  };
  const unshown = [
    `- a field's code (word/document.xml): "DOCPROPERTY Skelby"`,
    `- the words of WordArt or a watermark (word/header1.xml): "Skelby draft"`,
    `- a header or footer no page prints (word/header2.xml): "Skelby & Marl, first page"`,
  ];
  const alone = await find("Skelby");
  expect(alone).toEqual([
    '"Skelby" in Slipway guide.docx: 7 places',
    '- the body (word/document.xml): "Skelby Boat Club"; "The slipway opens in April.⟦picture, alt text \\"The badge of Skelby\\"⟧"',
    '- a comment (word/comments.xml): "Does Skelby agree?"',
    '- words a tracked change deletes (word/document.xml): "by Skelby"',
    ...unshown,
    '- docProps/core.xml, not in the folder: "Skelby slipway guide"',
    expect.stringContaining("Slipway guide.docx has no folder"),
  ]);
  expect((await find("Skelby & Marl"))[1]).toBe(unshown[2]);
  expect((await find("Ysmay Orde"))[1]).toContain("the author of a change or a comment");
  await ao("open", path);
  const lines = await find("skelby");
  expect(lines[0]).toBe('"skelby" in Slipway guide.docx: 8 places');
  for (const words of ["Skelby Boat Club", "The badge of Skelby", "Does Skelby agree?", "by Skelby", "Skelby slipway guide"]) expect(lines.slice(1, 6).join("\n")).toMatch(new RegExp(`^- [\\w-]+\\.md line \\d+: .*${words}`, "mu"));
  expect(lines.slice(6)).toEqual(unshown);
  expect((await find("Dunmarrow"))[0]).toMatch(/^"Dunmarrow" is nowhere in Slipway guide\.docx: /u);
});

test("a deck's words are found too, and any other file is refused with the kinds there are", async () => {
  expect(await ao("find", put("a deck"), "month")).toEqual({ exit: 0, text: expect.stringContaining("Slips are let by the month.") });
  expect(await ao("find", put("a workbook"), "month")).toEqual({ exit: 2, text: expect.stringMatching(/^ao find: it searches a Word file \(\.docx\) or a deck \(\.pptx\), and .*Slips\.xlsx is neither$/u) });
  expect(await ao("find", written("Cut.docx", new Uint8Array([80, 75, 3, 4])), "month")).toMatchObject({ exit: 2 });
});
