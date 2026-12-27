// ao check on a Word file whose pages are drawn: a contents list whose page numbers are not those its headings stand
// on, and a page that a change left with a table's last row alone or with nothing on it.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies } from "./testing/files.ts";
import { drawingInTurn, PAGE_BREAK, para, textPdf, toc, withTocStyles } from "./testing/toc.ts";
import { editMain, editStyles, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

type Pages = readonly (readonly string[])[];
/** What ao check says of `now` against `old`, a line a finding, where a layout draws `pages` of it and `before` of the old one. */
async function findings(now: string, old: string, pages: Pages, before: Pages = pages): Promise<string[]> {
  const { text } = await runAo(["check", now, "--against", old], drawingInTurn([textPdf(pages), textPdf(before)]));
  return text.split("\n").filter((l) => l.startsWith("- "));
}

/** A Word file set in the face the drawn pages are set in, as pages drawn in another end elsewhere. */
function lettings(body: string, header?: string): string {
  const file = wordFile("Lettings.docx", body, header);
  editStyles(file, (xml) => xml.replaceAll("Calibri", "Helvetica"));
  return file;
}

const HEADS = ["Rent", "Fences", "Water", "Gates"];
const said = (head: string): string => `Terms of the ${head.toLowerCase()}.`;
const file = (numbers: readonly number[]): string =>
  withTocStyles(
    lettings(toc(HEADS.map((h, k) => [1, h, String(numbers[k])] as const)) + HEADS.map((h) => PAGE_BREAK + para(h, "Heading1") + para(said(h))).join("")),
  );
const drawn = (numbers: readonly number[]): string[][] => [HEADS.map((h, k) => `${h} ${numbers[k]}`), ...HEADS.map((h) => [h, said(h)])];

describe("ao check on a Word file's pages", () => {
  it("names the entries of a contents list that give another page than their headings stand on", async () => {
    const right = [2, 3, 4, 5];
    const guessed = [1, 2, 6, 8];
    expect(await findings(file(guessed), file(right), drawn(guessed))).toEqual([
      '- the contents list, as LibreOffice ends the pages: it gives page 1 for "Rent", which is on page 2, page 2 for "Fences", which is on page 3, page 6 for "Water", which is on page 4, and 1 more are off. Write the page each heading stands on, or have Word update the list, as it numbers its pages.',
    ]);
    expect(await findings(file(right), file(right), drawn(right))).toEqual([]);
    // One page off may be another program's page end, and a list as wrong before is none of the change's.
    expect(await findings(file([2, 3, 4, 6]), file(right), drawn([2, 3, 4, 6]))).toEqual([]);
    expect(await findings(file(guessed), file(guessed), drawn(guessed))).toEqual([]);
  });

  it("tells headings of the same words in a contents list apart by their numbers", async () => {
    const heads = ["1 Water", "2 Gates", "2.1 Water"];
    const listed = heads.map((h, k) => [1, h, String(k + 2)] as const);
    const now = withTocStyles(lettings(toc(listed) + heads.map((h) => PAGE_BREAK + para(h, "Heading1") + para("Terms of it.")).join("")));
    expect(await findings(now, lettings(para("Terms.")), [listed.map(([, h, n]) => `${h} ${n}`), ...heads.map((h) => [h, "Terms of it."])])).toEqual([]);
  });

  it("names a page that holds a few lines in a file Word laid out only where Word starts the page there too, with no older file", async () => {
    const [mark, text] = ["<w:lastRenderedPageBreak/>", "Each gate is painted in May."];
    const gates = (onto: string): string =>
      lettings(para("The gates are ours.") + para(text).replace("<w:t ", `${onto}<w:t `) + para("The paint is green.").replace("<w:t ", `${onto === "" ? mark : ""}<w:t `));
    const alone = async (file: string): Promise<string[]> => {
      const { text: said } = await runAo(["check", file], drawingInTurn([textPdf([["The gates are ours."], [text, "The paint is green."]])]));
      return said.split("\n").filter((l) => l.startsWith("- "));
    };
    expect(await alone(gates(mark))).toEqual([expect.stringContaining('page 2, the last, as LibreOffice ends the pages: it holds only 2 lines, from "Each gate is painted in May."')]);
    expect(await alone(gates(""))).toEqual([]);
  });

  it("names a page of one line where the header numbers the pages by a field that holds no number yet", async () => {
    const lines = Array.from({ length: 30 }, (_, k) => `Term ${k + 1} of the orchard is kept.`);
    const header = '<w:p><w:r><w:t xml:space="preserve">Page </w:t></w:r><w:r><w:fldChar w:fldCharType="begin"/><w:instrText xml:space="preserve"> PAGE </w:instrText><w:fldChar w:fldCharType="separate"/><w:fldChar w:fldCharType="end"/></w:r></w:p>';
    const terms = (of: readonly string[]): string => lettings(of.map((l) => para(l)).join(""), header);
    expect(await findings(terms(lines), terms(lines.slice(1)), [["Page 1", ...lines.slice(0, 29)], ["Page 2", ...lines.slice(29)]], [["Page 1", ...lines.slice(1)]])).toEqual([
      expect.stringContaining('page 2, the last, as LibreOffice ends the pages: it holds only 1 line "Term 30 of the orchard is …"'),
    ]);
  });

  it("names a word that a column cuts in two on the drawn page, and not two words of the file under each other", async () => {
    const cell = (text: string): string => `<w:tc><w:tcPr><w:tcW w:w="900" w:type="dxa"/></w:tcPr>${para(text)}</w:tc>`;
    const rota = (...names: string[]): string =>
      lettings(`<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="900"/><w:gridCol w:w="900"/></w:tblGrid>${names.map((n) => `<w:tr>${cell(n)}${cell("9 to 5")}</w:tr>`).join("")}</w:tbl>${para("Swaps by Thursday.")}`);
    const cut = [["Feathers 9 to 5", "tonhaugh", "Cole 9 to 5", "Swaps by Thursday."]];
    expect(await findings(rota("Featherstonhaugh", "Cole"), rota("Marsh", "Cole"), cut, [["Marsh 9 to 5", "Cole 9 to 5", "Swaps by Thursday."]])).toEqual([
      `- the text, as LibreOffice ends the lines: a word is cut in two, as the column is too narrow: "Featherstonhaugh" after "Feathers" on page 1. Give that column more of the table's width, in its cells and in the table's grid alike.`,
    ]);
    expect(await findings(rota("Featherstonhaugh", "Cole"), rota("Featherstonhaugh", "Cole", "Marsh"), cut)).toEqual([]);
    const words = ["another", "an", "other"];
    expect(await findings(rota(...words), rota(...words, "Marsh"), [["an 9 to 5", "other 9 to 5", "Swaps by Thursday."]], [["another 9 to 5", "an 9 to 5", "other 9 to 5"]])).toEqual([]);
  });

  it("names a page a change left empty between two others", async () => {
    const pages = (breaks: number): string => lettings(para(said("Rent")) + PAGE_BREAK.repeat(breaks) + para(said("Gates")));
    expect(await findings(pages(2), pages(1), [[said("Rent")], [], [said("Gates")]], [[said("Rent")], [said("Gates")]])).toEqual([
      "- page 2, as LibreOffice ends the pages: it is empty. Take out one of the page breaks before it.",
    ]);
  });

  it("names a last page of lines to write on that ran over, and none that a page break starts", async () => {
    const rules = (n: number): string => para("________________").repeat(n);
    const drawn = [[said("Rent"), "________________"], ["________________"]];
    const one = lettings(para(said("Rent")) + rules(1));
    expect(await findings(lettings(para(said("Rent")) + rules(2)), one, drawn, [drawn[0] ?? []])).toEqual([
      "- page 2, as LibreOffice ends the pages: it holds no words, only lines to write on or empty lines that ran over from the page before. Take out as many of them as stand on it, so that the file ends on the page before.",
    ]);
    expect(await findings(lettings(para(said("Rent")) + rules(1) + PAGE_BREAK + rules(1)), one, drawn, [drawn[0] ?? []])).toEqual([]);
  });

  it("names lines run over onto a page more with a way that takes no words out, and no part that starts there", async () => {
    const lines = Array.from({ length: 32 }, (_, k) => `Term ${k + 1} of the orchard is kept.`);
    const text = (from: number, to: number): string => lines.slice(from, to).map((l) => para(l)).join("");
    const old = lettings(text(0, 26));
    expect(await findings(lettings(text(0, 32)), old, [lines.slice(0, 28), lines.slice(28)], [lines.slice(0, 26)])).toEqual([
      '- page 2, as LibreOffice ends the pages: the file was one page when it was opened, and its last 4 lines, from "Term 29 of the orchard is …" on, now stand on a second. If it should stay one page, gain the room from empty lines, the space between paragraphs or the margins.',
    ]);
    const part = (start: string): string => lettings(text(0, 28) + start + text(28, 32));
    const pages = [lines.slice(0, 28), ["Gates", ...lines.slice(28)]];
    expect(await findings(part(para("Gates", "Heading1")), old, pages, [lines.slice(0, 26)])).toEqual([]);
    expect(await findings(part(PAGE_BREAK + para("Gates")), old, pages, [lines.slice(0, 26)])).toEqual([]);
  });

  it("names the headings left at a page's foot with the line that leads into the table or the list on the next, all as one", async () => {
    const row = (...cells: readonly string[]): string => `<w:tr>${cells.map((c) => `<w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>${para(c)}</w:tc>`).join("")}</w:tr>`;
    const grid = (...rows: readonly (readonly string[])[]): string => `<w:tbl><w:tblPr><w:tblStyle w:val="TableGrid"/><w:tblW w:w="8000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/><w:gridCol w:w="4000"/></w:tblGrid>${rows.map((r) => row(...r)).join("")}</w:tbl>`;
    const roster = [["Day", "On duty"], ["Monday", "Marta Lind"], ["Tuesday", "Berta Dahl"]];
    const ring = [["Contact", "Phone"], ["Pump house", "To fill in"], ["Night watch", "To fill in"]];
    const terms = Array.from({ length: 40 }, (_, k) => `Term ${k + 1} of the orchard is kept.`);
    const [lead, fill] = ["Times are the same every week, and the roster hangs by the door.", "Fill in the phone numbers before this manual goes out."];
    const text = (from: number, to: number): string => terms.slice(from, to).map((l) => para(l)).join("");
    const last = Array.from({ length: 6 }, (_, k) => `Number ${k + 1} is read once a season.`);
    const book = (second: string): string => lettings(text(0, 25) + para("Duty roster", "Heading1") + para(lead) + grid(...roster) + text(25, 40) + para("Who to ring", "Heading1") + para(fill) + second);
    const pages = (...end: readonly string[]): Pages => [[...terms.slice(0, 25), "Duty roster", lead], [...roster.map((r) => r.join("\t")), ...terms.slice(25), "Who to ring", fill], end];
    const old = lettings(text(0, 3));
    expect(await findings(book(grid(...ring)), old, pages(...ring.map((r) => r.join("\t"))), [terms.slice(0, 3)])).toEqual([
      '- pages 1 and 2, as LibreOffice ends the pages: each ends with a heading and a line, and what it heads starts the next page: "Duty roster" and "Who to ring". Set "keep with next" (w:keepNext) on each heading and on what stands under it there.',
    ]);
    // One whose pages ended so under other headings has them as they were.
    const before = (t: string): string => t.replace("Duty roster", "Shifts").replace("Who to ring", "Phones");
    const other = book(grid(...ring));
    editMain(other, before);
    const shown = pages(...ring.map((r) => r.join("\t")));
    expect(await findings(book(grid(...ring)), other, shown, shown.map((p) => p.map(before)))).toEqual([]);
    // Where the text itself goes on, a line of it stands under its heading.
    expect(await findings(book(last.map((l) => para(l)).join("")), old, pages(...last), [terms.slice(0, 3)])).toEqual([
      `- page 1, as LibreOffice ends the pages: its last lines are the heading "Duty roster" and the line under it "Times are the same every week, …", and the text under them starts page 2. Set "keep with next" (w:keepNext) on the heading and on what stands under it there.`,
    ]);
  });

  it("asks for each heading with such a line under it to go with its text, where one stands at a page's foot", async () => {
    const heads = ["Pumps", "Sluices", "Hoses"];
    const terms = Array.from({ length: 40 }, (_, k) => `Term ${k + 1} of the orchard is kept.`);
    const part = (k: number, from: number, to: number): string[] => [heads[k] ?? "", `Last read: ${k + 3} May`, ...terms.slice(from, to)];
    const book = (label = "Last read"): string => lettings(terms.slice(0, 25).map((l) => para(l)).join("") + [part(0, 25, 30), part(1, 30, 35), part(2, 35, 40)].map(([h = "", under = "", ...ls]) => para(h, "Heading1") + para(under.replace("Last read", label)) + ls.map((l) => para(l)).join("")).join(""));
    const pages = (label = "Last read"): Pages => {
      const [a, b, c] = [part(0, 25, 30), part(1, 30, 35), part(2, 35, 40)].map((ls) => ls.map((l) => l.replace("Last read", label)));
      return [[...terms.slice(0, 25), ...(a ?? []).slice(0, 2)], [...(a ?? []).slice(2), ...(b ?? []), ...(c ?? [])]];
    };
    const old = lettings(para("Term 1 of the orchard is kept."));
    expect(await findings(book(), old, pages(), [["Term 1 of the orchard is kept."]])).toEqual([
      `- page 1, as LibreOffice ends the pages: its last lines are the heading "Pumps" and the one short line under it "Last read: 3 May", and the text under them starts page 2. Set "keep with next" (w:keepNext) on the heading and on what stands under it there, and on the 2 other headings with a line "Last read:" under them, and on that line, so that no page ends so next.`,
    ]);
  });

  it("names the lines to sign, in a table too, and the end of a letter alone on a page, and no part under its own heading", async () => {
    const terms = Array.from({ length: 28 }, (_, k) => `Term ${k + 1} of the orchard is kept.`);
    const text = terms.map((l) => para(l)).join("");
    const cell = (words: string): string => `<w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>${para(words)}</w:tc>`;
    const rows = [["For the orchard", "For the grower"], ["Signature: __________", "Signature: __________"], ["Name: Marta Lind", "Name: __________"], ["Date: __________", "Date: __________"]];
    const block = `<w:tbl><w:tblPr><w:tblW w:w="8000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/><w:gridCol w:w="4000"/></w:tblGrid>${rows.map((r) => `<w:tr>${r.map(cell).join("")}</w:tr>`).join("")}</w:tbl>`;
    const old = lettings(text);
    const over = (end: string, drawnThere: readonly string[]): Promise<string[]> => findings(lettings(text + end), old, [terms, drawnThere], [terms]);
    const mend = 'Bring them back with less space above them on the page before, or set "keep with next" (w:keepNext) on the lines before them, so that the text over them goes along.';
    expect(await over(block, rows.map((r) => r.join("\t")))).toEqual([
      `- page 2, as LibreOffice ends the pages: it holds only the lines to sign, "For the orchard For the grower" to "Date: __________ Date: __________", apart from the text they sign. ${mend}`,
    ]);
    const close = ["Yours sincerely,", "Marta Lind", "For the orchard's keepers", "Lower Mill"];
    expect(await over(close.map((l) => para(l)).join(""), close)).toEqual([
      `- page 2, as LibreOffice ends the pages: it holds only the end of the letter, "Yours sincerely," to "Lower Mill", apart from its text. ${mend}`,
    ]);
    const cut = ["Keeper: __________", "Date: __________"];
    expect(await findings(lettings(text + cut.map((l) => para(l)).join("")), old, [[...terms, cut[0] ?? ""], cut.slice(1)], [terms])).toEqual([
      `- page 2, as LibreOffice ends the pages: it holds only the last of the lines to sign, "Date: __________", apart from the others and the text they sign. ${mend}`,
    ]);
    const back = ["Key returned", "Date: __________", "Taken back by: __________"];
    expect(await over(para("Key returned", "Heading1") + back.slice(1).map((l) => para(l)).join(""), back)).toEqual([]);
  });

  it("names a number that a line's end cuts in two between its groups, and none that stands whole or may be two", async () => {
    const [sums, heat] = ["Tre tilbud: 1 240 000 kr, 1 385 000 kr og 1 410 000 kr.", "Vi løp 5 100 meter i går."];
    const file = (text: string): string => lettings(para(text) + para(heat));
    const drawn = (...lines: readonly string[]): Pages => [[...lines, "Vi løp 5", "100 meter i går."]];
    const cut = drawn("Tre tilbud: 1 240 000 kr, 1", "385 000 kr og 1 410", "000 kr.");
    const whole = drawn("Tre tilbud: 1 240 000 kr,", "1 385 000 kr og 1 410 000 kr.");
    const old = lettings(para("Tilbud."));
    expect(await findings(file(sums), old, cut, [["Tilbud."]])).toEqual([
      '- the text, as LibreOffice ends the lines: numbers are cut in two at the end of a line: "1 385 000" after "1" on page 1 and "1 410 000" after "1 410" on page 1. Put no-break spaces (U+00A0) between the groups of each number, so that it stays on one line.',
    ]);
    expect(await findings(file(sums), old, whole, [["Tilbud."]])).toEqual([]);
    expect(await findings(file(sums), file(`${sums} `), cut, cut)).toEqual([]);
    const pounds = findings(file("The fair cost 13 720 £ less."), old, drawn("The fair cost 13", "720 £ less."), [["Tilbud."]]);
    expect(await pounds).toEqual([expect.stringContaining('a number is cut in two at the end of a line: "13 720" after "13" on page 1.')]);
  });

  it("names a label parted from its line to write on where another stands before it, and no blank of a sentence", async () => {
    const [line, blank] = ["For the mill: ________ For the yard: ________", "Signed on the ____ day of ____ by the mill."];
    const file = (text: string): string => lettings(para(text) + para(blank));
    const drawn = (...lines: readonly string[]): Pages => [[...lines, "Signed on the ____ day of", "____ by the mill."]];
    const parted = drawn("For the mill: ________ For the yard:", "________");
    expect(await findings(file(line), file(`${line} `), parted, drawn(line))).toEqual([
      '- the text, as LibreOffice ends the lines: a label ends a line and its line to write on stands on the next: "For the yard:" on page 1. Make the lines to write on shorter, or give each label a line of its own.',
    ]);
    expect(await findings(file(line), file(`${line} `), parted, parted)).toEqual([]);
  });

  it("names a § that a line's end parts from its number, and none of a file that writes them so", async () => {
    const terms = "The keeper pays what § 4.3 and § 5 ask of the grower in a dry year.";
    const drawn: Pages = [["The keeper pays what § 4.3 and §", "5 ask of the grower in a dry year."]];
    const said =
      '- the text, as LibreOffice ends the lines: a line ends with § and the next begins with its number: "§ 5" on page 1. Put a no-break space (U+00A0) behind each §, so that its number stays beside it.';
    expect(await findings(lettings(para(terms)), lettings(para("Keeper.")), drawn, [["Keeper."]])).toEqual([said]);
    expect(await findings(lettings(para(terms)), lettings(para("As § 2 says.")), drawn, [["As § 2 says."]])).toEqual([]);
  });

  it("names a short table whose last rows stand alone on a page, under its header again, and none that other words follow there", async () => {
    const terms = Array.from({ length: 27 }, (_, k) => `Term ${k + 1} of the orchard is kept.`);
    const cell = (words: string, head: boolean): string => `<w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr><w:p><w:r>${head ? "<w:rPr><w:b/></w:rPr>" : ""}<w:t>${words}</w:t></w:r></w:p></w:tc>`;
    const rows = [["Tool", "Where it hangs"], ["Ladder", "In the barn"], ["Saw", "By the door"], ["Rake", "Under the stairs"]];
    const grid = `<w:tbl><w:tblPr><w:tblStyle w:val="TableGrid"/><w:tblW w:w="8000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/><w:gridCol w:w="4000"/></w:tblGrid>${rows.map((r, k) => `<w:tr>${k === 0 ? "<w:trPr><w:tblHeader/></w:trPr>" : ""}${r.map((c) => cell(c, k === 0)).join("")}</w:tr>`).join("")}</w:tbl>`;
    const text = terms.map((l) => para(l)).join("");
    const [head, ladder, saw, rake] = rows.map((r) => r.join("\t")) as [string, string, string, string];
    const before = [["Tools."], ["Saws."]];
    const old = lettings(para("Tools.") + para("Saws."));
    const split = [[...terms, head, ladder], [head, saw, rake]];
    const said = '- page 1, as LibreOffice ends the pages: the table "Tool Where it hangs" starts near its foot and splits, its last 2 rows on page 2, which holds nothing else. Set "keep with next" (w:keepNext) on the paragraphs of its rows, but not the last row\'s, and on the heading and the lines right over it that lead to it, so that they go along.';
    expect(await findings(lettings(`${text}${grid}<w:p/>`), old, split, before)).toEqual([said]);
    const [titled, led] = [["Where the tools hang"], ["Where the tools hang", "The keeper has the key."]].map((over) => [...terms.slice(over.length), ...over, head, ladder]) as [string[], string[]];
    const under = (over: readonly string[]): string => `${terms.slice(over.length).map((l) => para(l)).join("")}${over.map((l, k) => para(l, k === 0 ? "Heading1" : undefined)).join("")}${grid}<w:p/>`;
    const lead = (words: string) => [expect.stringContaining(`but not the last row's, and on the heading "Where the tools hang" over it${words}, so that they go along.`)];
    expect(await findings(lettings(under(["Where the tools hang"])), old, [titled, [head, saw, rake]], before)).toEqual(lead(""));
    expect(await findings(lettings(under(["Where the tools hang", "The keeper has the key."])), old, [led, [head, saw, rake]], before)).toEqual(lead(" and the line between them"));
    const more = "Each tool goes back at dusk.";
    expect(await findings(lettings(text + grid + para(more)), old, [split[0] ?? [], [head, saw, rake, more]], before)).toEqual([]);
  });

  it("names a last page in two columns with all its text in the first, and none with text in both", async () => {
    const terms = Array.from({ length: 54 }, (_, k) => `Term ${k + 1} of the orchard is kept.`);
    const body = terms.map((l) => para(l)).join("");
    const file = (count: number): string => {
      const name = lettings(body);
      editMain(name, (xml) => xml.replace("</w:sectPr>", `<w:cols w:num="${count}" w:space="720"/></w:sectPr>`));
      return name;
    };
    const first = terms.slice(0, 14).map((l, k) => `${l}\t${terms[k + 14]}`);
    const said = "- page 2, the last, as LibreOffice ends the pages: its text stands in the first column alone, and the rest of the page beside it is empty. End the text with a continuous section break, over which Word makes the columns equally long.";
    const alone = [first, terms.slice(28)];
    const even = [first, terms.slice(28, 41).map((l, k) => `${l}\t${terms[k + 41]}`)];
    const old = lettings(para("Terms."));
    expect(await findings(file(2), old, alone, [["Terms."]])).toEqual([said]);
    expect(await findings(file(2), old, even, [["Terms."]])).toEqual([]);
    expect(await findings(file(1), old, alone, [["Terms."]])).toEqual([]);
  });

  it("names a table's row a page's end cuts in two, with a mend that leaves no header row alone", async () => {
    const lines = Array.from({ length: 30 }, (_, k) => `Term ${k + 1} of the orchard is kept.`);
    const cell = (...words: readonly string[]): string => `<w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>${words.map((w) => para(w)).join("")}</w:tc>`;
    const duties = ["Prune the trees in winter.", "Pick the fruit in autumn.", "Mend the fences in spring.", "Clear the ditch in summer."];
    const body = `${lines.map((l) => para(l)).join("")}<w:tbl><w:tblPr><w:tblW w:w="8000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/><w:gridCol w:w="4000"/></w:tblGrid><w:tr>${cell("Grower")}${cell("Duties")}</w:tr><w:tr>${cell("Marta Lind")}${cell(...duties)}</w:tr></w:tbl>${para("Signed at the gate.")}`;
    const pages = [[...lines, "Grower\tDuties", `Marta Lind\t${duties[0]}`, `\t${duties[1]}`], [...duties.slice(2).map((d) => `\t${d}`), "Signed at the gate."]];
    const old = lettings(lines.map((l) => para(l)).join(""));
    expect(await findings(lettings(body), old, pages, [lines.slice(0, 28), lines.slice(28)])).toEqual([
      '- page 1, as LibreOffice ends the pages: it ends inside a row of the table "Marta Lind Prune the trees in …", whose other lines are on page 2. Keep each row of the table on one page (w:cantSplit), and its first row with the one under it (w:keepNext in its paragraphs).',
    ]);
  });

  it("names such a row of a table that has its lines of its own and a style that draws none, where its first row heads it", async () => {
    const lines = Array.from({ length: 30 }, (_, k) => `Term ${k + 1} of the orchard is kept.`);
    const cell = (...words: readonly string[]): string => `<w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>${words.map((w) => para(w)).join("")}</w:tc>`;
    const duties = ["Prune the trees in winter.", "Pick the fruit in autumn.", "Mend the fences in spring.", "Clear the ditch in summer."];
    const edges = ["top", "bottom", "insideH"].map((e) => `<w:${e} w:val="single" w:sz="4" w:space="0" w:color="808080"/>`).join("");
    const table = `<w:tbl><w:tblPr><w:tblStyle w:val="TableNormal"/><w:tblW w:w="8000" w:type="dxa"/><w:tblBorders>${edges}</w:tblBorders></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:trPr><w:tblHeader/></w:trPr>${cell("Grower")}${cell("Duties")}</w:tr><w:tr>${cell("Marta Lind")}${cell(...duties)}</w:tr></w:tbl>`;
    const text = lines.map((l) => para(l)).join("");
    const pages = [[...lines, "Grower\tDuties", `Marta Lind\t${duties[0]}`, `\t${duties[1]}`], ["Grower\tDuties", ...duties.slice(2).map((d) => `\t${d}`), "Signed at the gate."]];
    const file = lettings(`${text}${table}${para("Signed at the gate.")}`);
    editStyles(file, (xml) => xml.replace("</w:styles>", '<w:style w:type="table" w:styleId="TableNormal"><w:name w:val="Normal Table"/></w:style></w:styles>'));
    expect(await findings(file, lettings(text), pages, [lines.slice(0, 28), lines.slice(28)])).toEqual([
      expect.stringContaining('it ends inside a row of the table "Marta Lind Prune the trees in …", whose other lines are on page 2.'),
    ]);
  });

  it("keeps the last two rows together where the cut one is the last, which would stand on the next page alone", async () => {
    const lines = Array.from({ length: 29 }, (_, k) => `Term ${k + 1} of the orchard is kept.`);
    const cell = (...words: readonly string[]): string => `<w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>${words.map((w) => para(w)).join("")}</w:tc>`;
    const duties = ["Prune the trees in winter.", "Pick the fruit in autumn.", "Mend the fences in spring.", "Clear the ditch in summer."];
    const rows = [cell("Grower") + cell("Duties"), cell("Ines Ode") + cell("Keep the gate."), cell("Marta Lind") + cell(...duties)];
    const table = (last: string): string => `<w:tbl><w:tblPr><w:tblW w:w="8000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/><w:gridCol w:w="4000"/></w:tblGrid>${rows.map((r) => `<w:tr>${r}</w:tr>`).join("")}${last}</w:tbl>`;
    const file = (last = ""): string => lettings(`${lines.map((l) => para(l)).join("")}${table(last)}${para("Signed at the gate.")}`);
    const first = [...lines, "Grower\tDuties", "Ines Ode\tKeep the gate.", `Marta Lind\t${duties[0]}`, `\t${duties[1]}`];
    const rest = duties.slice(2).map((d) => `\t${d}`);
    const old = lettings(lines.map((l) => para(l)).join(""));
    expect(await findings(file(), old, [first, [...rest, "Signed at the gate."]], [lines.slice(0, 28), lines.slice(28)])).toEqual([
      expect.stringContaining("Keep each row of the table on one page (w:cantSplit), and its first two and its last two rows together (w:keepNext in the paragraphs of the first row and of the last but one)."),
    ]);
    // Another row under the cut one goes over with it.
    const more = `<w:tr>${cell("Tove Berg")}${cell("Count the crates.")}</w:tr>`;
    expect(await findings(file(more), old, [first, [...rest, "Tove Berg\tCount the crates.", "Signed at the gate."]], [lines.slice(0, 28), lines.slice(28)])).toEqual([expect.stringContaining("and its first row with the one under it")]);
  });

  it("names a cut row beside its table's own name where the table stands under a heading", async () => {
    const lines = Array.from({ length: 28 }, (_, k) => `Term ${k + 1} of the orchard is kept.`);
    const cell = (...words: readonly string[]): string => `<w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>${words.map((w) => para(w)).join("")}</w:tc>`;
    const duties = ["Prune the trees in winter.", "Pick the fruit in autumn.", "Mend the fences in spring.", "Clear the ditch in summer."];
    const heading = '<w:p><w:pPr><w:outlineLvl w:val="0"/></w:pPr><w:r><w:t>Who does what</w:t></w:r></w:p>';
    const body = `${lines.map((l) => para(l)).join("")}${heading}<w:tbl><w:tblPr><w:tblW w:w="8000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/><w:gridCol w:w="4000"/></w:tblGrid><w:tr>${cell("Grower")}${cell("Duties")}</w:tr><w:tr>${cell("Marta Lind")}${cell(...duties)}</w:tr></w:tbl>${para("Signed at the gate.")}`;
    const pages = [[...lines, "Who does what", "Grower\tDuties", `Marta Lind\t${duties[0]}`, `\t${duties[1]}`], [...duties.slice(2).map((d) => `\t${d}`), "Signed at the gate."]];
    const old = lettings(lines.map((l) => para(l)).join(""));
    expect((await findings(lettings(body), old, pages, [lines]))[0]).toEqual(
      expect.stringContaining('it ends inside a row of the table "Grower Duties" under "Who does what", "Marta Lind Prune the trees in …", whose other lines are on page 2.'),
    );
  });
});
