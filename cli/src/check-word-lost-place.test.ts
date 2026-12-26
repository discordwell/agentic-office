// ao check on what a script leaves out as it writes a Word file's words anew: where the figures of a table and a line in
// the middle stood, a table's lines, and the look of a header, as python-docx's `cell.text = …`, `add_table` and
// `paragraph.text = …` do.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies } from "./testing/files.ts";
import { editStyles, withStyles, wordFile } from "./testing/word.ts";
import { run } from "./testing/word-links.ts";

afterEach(removeCopies);

const at = (jc: string, words: string, look = ""): string => `<w:p>${jc === "" ? "" : `<w:pPr><w:jc w:val="${jc}"/></w:pPr>`}${run(words, look === "" ? "" : `<w:rPr>${look}</w:rPr>`)}</w:p>`;
const LINES = `<w:tblBorders>${["top", "left", "bottom", "right", "insideH", "insideV"].map((s) => `<w:${s} w:val="single" w:sz="4" w:space="0" w:color="808080"/>`).join("")}</w:tblBorders>`;
const ROWS = [["Boat", "Berths", "Due"], ["Skiff", "12", "£150"], ["Gig", "4", "£250"], ["Barge", "2", "£900"]] as const;

interface Made {
  readonly barge?: string;
  /** Where the last row's due stands, and where all other figures do. */
  readonly last?: string;
  readonly others?: string;
  readonly lines?: string;
  readonly style?: string;
}
const table = ({ barge = "£900", last = "right", others = "right", lines = LINES, style = "" }: Made): string =>
  `<w:tbl><w:tblPr>${style}<w:tblW w:w="9000" w:type="dxa"/>${lines}</w:tblPr><w:tblGrid>${'<w:gridCol w:w="3000"/>'.repeat(3)}</w:tblGrid>${ROWS.map(
    (row, r) => `<w:tr>${row.map((words, c) => `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr>${at(c === 0 ? "" : r === 3 && c === 2 ? last : others, words === "£900" ? barge : words)}</w:tc>`).join("")}</w:tr>`,
  ).join("")}</w:tbl>`;
/** The dues of a quay, where a table with no style has no lines, as in Word. */
function dues(made: Made = {}, open = at("center", "Dues are paid in April at the boathouse.")): string {
  const file = wordFile("Dues.docx", `${open}${table(made)}${at("", "The list hangs at the slipway.")}`);
  editStyles(file, (xml) => xml.replace(/(<w:style w:type="table" w:default="1".*?)<w:tblBorders>.*?<\/w:tblBorders>/su, "$1"));
  return file;
}

async function findings(now: string, old: string): Promise<string[]> {
  const { text } = await runAo(["check", now, "--against", old], { PATH: "" });
  return text.split("\n").filter((l) => l.startsWith("- "));
}

it("names a figure written anew that stands at the left where its column stands at the right", async () => {
  expect(await findings(dues({ barge: "£950", last: "" }), dues())).toEqual([
    '- the table "Boat | Berths | Due": "£950" stands at the left now, where the rest of its column stands at the right. Set it at the right again (python-docx: cell.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.RIGHT).',
  ]);
  // Set there on purpose, one whose words stand, and a table whose style says where its words stand.
  expect(await findings(dues({ barge: "£950", last: "left" }), dues())).toEqual([]);
  expect(await findings(dues({ last: "" }), dues())).toEqual([]);
  const styled = dues({ barge: "£950", last: "", style: '<w:tblStyle w:val="Dues"/>' });
  withStyles(styled, '<w:style w:type="table" w:styleId="Dues"><w:name w:val="Dues"/><w:tblStylePr w:type="lastRow"><w:pPr><w:jc w:val="right"/></w:pPr></w:tblStylePr></w:style>');
  expect(await findings(styled, dues())).toEqual([]);
});

it("names a table made anew without its lines and with its figures at the left", async () => {
  expect(await findings(dues({ barge: "£950", last: "", others: "", lines: "" }), dues())).toEqual([
    '- the table "Boat | Berths | Due": its 6 figures stood at the right and stand at the left now: "12", "£150", "4" and 3 more. Set them at the right again (python-docx: cell.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.RIGHT).',
    `- the table "Boat | Berths | Due": it had lines and has none now. Give it the lines that it had (the w:tblBorders of the old table's w:tblPr).`,
  ]);
  const none = LINES.replaceAll('w:val="single"', 'w:val="nil"');
  expect(await findings(dues({ lines: none }), dues())).toEqual([]);
  expect(await findings(dues({ barge: "£950", lines: "" }), dues({ lines: "" }))).toEqual([]);
});

it("names the table style that gave a table its lines", async () => {
  const grid = (style: string): string => {
    const file = dues({ lines: "", style });
    withStyles(file, `<w:style w:type="table" w:styleId="Quay"><w:name w:val="Quay lines"/><w:tblPr>${LINES}</w:tblPr></w:style>`);
    return file;
  };
  expect(await findings(grid(""), grid('<w:tblStyle w:val="Quay"/>'))).toEqual(['- the table "Boat | Berths | Due": it had lines and has none now. Give it its table style again, "Quay lines".']);
});

it("names a line that stood in the middle and was written anew", async () => {
  const moved = "Dues are paid in May at the boathouse.";
  expect(await findings(dues({}, at("", moved)), dues())).toEqual([
    `- the text: a line that stood in the middle stands at the left now: "${moved}". Set it in the middle again (python-docx: p.alignment = WD_ALIGN_PARAGRAPH.CENTER).`,
  ]);
  expect(await findings(dues({}, at("left", moved)), dues())).toEqual([]);
  expect(await findings(dues({}, at("", "Every boat has a berth.")), dues())).toEqual([]);
});

it("names a header whose look went as its words were written anew", async () => {
  const headed = (words: string, look: string): string => wordFile("Dues.docx", at("", "The list hangs at the slipway."), at("", words, look));
  const LOOK = '<w:b/><w:color w:val="1F3A5F"/>';
  expect(await findings(headed("Heron Rowers, dues for 2027", ""), headed("Heron Rowers, dues for 2026", LOOK))).toEqual([
    '- the header: a paragraph lost the look it had and shows as plain text now: "Heron Rowers, dues for 2027" (bold and in colour). Write the words into the run that held the old ones (python-docx: p.runs[0].text, not p.text), or give it that look again.',
  ]);
  expect(await findings(headed("Heron Rowers, dues for 2027", LOOK), headed("Heron Rowers, dues for 2026", LOOK))).toEqual([]);
});
