// What a line of a Word file is read as where the file holds more than plain words: fields, hidden words, notes, changes
// that wait, and markup as other programs write it.
import { expect, it } from "vitest";
import { linesOf, texts } from "../testing/calls.ts";
import { over, related } from "../testing/over.ts";
import { edited, field, link, noteMark, para, run, tracked, word } from "../testing/word.ts";
import { cell, file, grid, lines, p, saved, under, written } from "../testing/word-folder.ts";

const mark = (type: string): string => `<w:r><w:fldChar w:fldCharType="${type}"/></w:r>`;
const code = (text: string): string => `<w:r><w:instrText xml:space="preserve"> ${text} </w:instrText></w:r>`;
const hidden = (text: string): string => `<w:r><w:rPr><w:vanish/></w:rPr><w:t>${text}</w:t></w:r>`;
/** Words with elements of a look. */
const looking = (text: string, look: string): string => `<w:r><w:rPr>${look}</w:rPr><w:t xml:space="preserve">${text}</w:t></w:r>`;
const style = (type: string, id: string, look: string, more = ""): string => `<w:style w:type="${type}" w:styleId="${id}"><w:name w:val="${id}"/>${more}<w:rPr>${look}</w:rPr></w:style>`;

it("a field is one sign with its name and what it shows, one inside another too, and one over two paragraphs has its part in each", async () => {
  const nested = mark("begin") + code("IF") + field("NUMPAGES", "9") + mark("separate") + run("nine") + mark("end");
  const over = [para(mark("begin") + code("TOC \\h") + mark("separate") + run("Intro")), para(run("Terms") + mark("end") + run(" after"))];
  expect(await texts(file(para(run("Page ") + field("PAGE \\* MERGEFORMAT", "4") + run(" of ") + nested), ...over))).toEqual(['Page ⟦field PAGE: "4"⟧ of ⟦field IF { NUMPAGES }: "nine"⟧', '⟦field TOC: "Intro"⟧', '⟦field TOC: "Terms"⟧ after']);
});

it("hidden words stand on their line as such, in a style too, and two styles that both hide show", async () => {
  const styles = '<w:style w:type="paragraph" w:styleId="Secret"><w:name w:val="Secret"/><w:rPr><w:vanish/></w:rPr></w:style><w:style w:type="character" w:styleId="Also"><w:name w:val="Also"/><w:rPr><w:vanish/></w:rPr></w:style>';
  const from = word(para(run("Seen ") + hidden("unseen")) + para(`${run("Gone.")}<w:r><w:rPr><w:rStyle w:val="Also"/></w:rPr><w:t>Back.</w:t></w:r>`, { props: '<w:pStyle w:val="Secret"/>' }), { styles });
  expect((await texts(from)).map((t) => t.replace("[Secret] ", ""))).toEqual(['Seen ⟦hidden text: "unseen"⟧', '⟦hidden text: "Gone."⟧Back.']);
});

it("notes are numbered in the order that the text refers to them, whatever their ids", async () => {
  const from = word(para(run("A") + noteMark(5) + run(" B") + noteMark(2)), { footnotes: { 2: "second", 5: "first" } });
  expect((await texts(from)).map((t) => t.replace(/\[Footnote[^\]]*\] /gu, ""))).toEqual(["A[^1] B[^2]", "[^1]: first", "[^2]: second"]);
});

it("a paragraph, a row or a whole table that a pending change takes out is no line, and its change is told at the line beside it", async () => {
  const BY = 'w:author="Tove Berg" w:date="2027-03-02T09:00:00Z"';
  const gone = para(tracked("del", 8, "Old clause."), { props: `<w:rPr><w:del w:id="7" ${BY}/></w:rPr>` });
  const row = (id: number, text: string): string => `<w:trPr><w:del w:id="${id}" ${BY}/></w:trPr><w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr>${para(tracked("del", id + 1, text))}</w:tc>`;
  const kept = `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr>${p("Kept")}</w:tc>`;
  const shown = async (...blocks: readonly string[]): Promise<unknown> => (await linesOf(file(...blocks))).map((l) => [l.text.replace(/^.*(?=⟦table)/u, ""), ...l.pending.flatMap((x) => (x.text === "" ? [] : [x.text]))]);
  expect(await shown(p("First."), gone, p("Next."))).toEqual([["First."], ["Next.", expect.stringContaining("Old clause.")]]);
  expect(await shown(p("Keep."), gone)).toEqual([["Keep.", expect.stringContaining("Old clause.")]]);
  expect(await shown(grid("", kept, row(5, "Gone")), p("After."))).toEqual([[expect.stringContaining("1 row")], ["| Kept |", expect.stringContaining("Gone")], ["After."]]);
  expect(await shown(grid("", row(5, "Old"), row(15, "Older")), p("After."))).toEqual([["After.", expect.stringContaining("Old"), expect.stringContaining("Older")]]);
});

it("a file whose markup is in other prefixes than Office's own, or in none, is read and saved as one in those is", async () => {
  const edit = written(["Words here", "[centered] **Words** there"]);
  const plain = file(p("Words here."), p("End."));
  const twin = await saved(plain, edit);
  for (const [open, attr] of [["x:", "x:"], ["", "y:"]] as const) {
    const declared = open === "" ? 'xmlns:y="$1" xmlns="$1"' : 'xmlns:x="$1"';
    const other = edited(plain, "/word/document.xml", (x) => x.replaceAll(/(<\/?)w:/gu, `$1${open}`).replaceAll(/ w:(?=\w+=)/gu, ` ${attr}`).replace(/xmlns:w="([^"]*)"/u, declared));
    expect(Buffer.from(other).equals(plain)).toBe(false);
    const s = await saved(other, edit);
    expect([await lines(other), s.outcome, s.lines, s.xml()]).toEqual([await lines(plain), "applied", twin.lines, twin.xml()]);
  }
});

it("words with a look stand between its marks, in tags where two marks cross, and a sign that would be read has a backslash", async () => {
  const [B, I, U] = ["<w:b/>", "<w:i/>", '<w:u w:val="single"/>'];
  const raised = (how: string): string => looking("2", `<w:vertAlign w:val="${how}"/>`);
  const cases: readonly (readonly [string, string])[] = [
    [looking("one", B) + looking("two", B + I) + looking("three", I), "<b>one<i>two</i></b><i>three</i>"],
    [looking("fee", B) + run(" ") + looking("fee", I) + run(" ") + looking("fee", "<w:strike/>") + run(" ") + looking("fee", U), "**fee** *fee* ~~fee~~ <u>fee</u>"],
    [run("x") + raised("superscript") + run(" H") + raised("subscript") + run("O"), "x<sup>2</sup> H<sub>2</sub>O"],
    [run("Signature: ") + looking("          ", U), "Signature: <u>          </u>"],
    [run("rises to ") + looking("$7.25 ", B) + run("a month"), "rises to **$7.25** a month"],
    [link("rIdA", looking("appeals page", B)), "**[appeals page](https://tolvey.example/a)**"],
    [link("rIdB", run("^1aa")), "[\\^1aa](<https://tolvey.example/a b>)"],
    [run("rates * 1.1 and a *b* c"), "rates * 1.1 and a *b\\* c"],
    [run("# no heading"), "\\# no heading"],
    [run("[draft] 8\u00a0a.m."), "\\[draft] 8⍽a.m."],
  ];
  const from = word(cases.map(([runs]) => para(runs)).join(""), { links: { rIdA: "https://tolvey.example/a", rIdB: "https://tolvey.example/a b" } });
  expect(await lines(from)).toEqual(cases.map(([, line]) => line));
});

it("bold in a paragraph's style and in a word's style is not bold, however the word's style comes by it, and set by hand it is", async () => {
  const styles = style("paragraph", "Strong", "<w:b/>") + style("character", "Emph", "<w:b/>") + style("character", "Child", "", '<w:basedOn w:val="Emph"/>');
  const line = (look: string): string => para(looking("Rates", look), { props: '<w:pStyle w:val="Strong"/>' });
  const from = word(["", '<w:rStyle w:val="Emph"/>', '<w:rStyle w:val="Child"/>', '<w:rStyle w:val="Emph"/><w:b/>', '<w:rStyle w:val="Emph"/><w:b w:val="0"/>'].map(line).join(""), { styles });
  expect(await lines(from)).toEqual(["Rates", "[other formatting] Rates", "[other formatting] Rates", "Rates", "[other formatting] Rates"]);
});

it("a table's style gives its first row and its last column their look where the table asks for them, in both forms of asking", async () => {
  const styles = '<w:style w:type="table" w:styleId="Rowed"><w:name w:val="Rowed"/><w:tblStylePr w:type="firstRow"><w:rPr><w:b/></w:rPr></w:tblStylePr><w:tblStylePr w:type="lastCol"><w:rPr><w:i/></w:rPr></w:tblStylePr></w:style>';
  const rows = async (look: string): Promise<string[]> => (await lines(word(grid(`<w:tblStyle w:val="Rowed"/><w:tblLook ${look}/>`, cell("Boat") + cell("Fee"), cell("Gig") + cell("27")) + p("End."), { styles }))).slice(1, 3);
  expect(await rows('w:firstRow="1" w:lastColumn="0"')).toEqual(["| **Boat** | **Fee** |", "| Gig | 27 |"]);
  expect(await rows('w:firstRow="0"')).toEqual(["| Boat | Fee |", "| Gig | 27 |"]);
  expect(await rows('w:val="0120"')).toEqual(["| **Boat** | ***Fee*** |", "| Gig | *27* |"]);
});

it("a font of the theme is read by its name, by the file's language where the theme names one a script, and is not guessed", async () => {
  const face = (latin: string, east: string, more = ""): string => `<a:latin typeface="${latin}"/><a:ea typeface="${east}"/><a:cs typeface=""/>${more}`;
  const theme = `<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="T"><a:themeElements><a:fontScheme name="T"><a:majorFont>${face("Georgia", "", '<a:font script="Jpan" typeface="MS Gothic"/>')}</a:majorFont><a:minorFont>${face("Calibri", "SimSun")}</a:minorFont></a:fontScheme></a:themeElements></a:theme>`;
  const body = para(looking("Words 日本", '<w:rFonts w:asciiTheme="majorHAnsi" w:hAnsiTheme="majorHAnsi" w:ascii="Arial" w:eastAsiaTheme="minorEastAsia"/>')) + para(looking("日本", '<w:rFonts w:hint="eastAsia" w:eastAsiaTheme="majorEastAsia"/>'));
  const themed = (settings: string): Uint8Array =>
    over(word(body, { settings }), {
      "/word/theme/theme1.xml": theme,
      "/word/_rels/document.xml.rels": related('<Relationship Id="rIdTheme" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="theme/theme1.xml"/>'),
      "/[Content_Types].xml": (xml) => xml.replace("</Types>", '<Override PartName="/word/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/></Types>'),
    });
  const FIRST = "[Latin font Georgia · East Asian font SimSun] Words 日本";
  expect(await lines(themed('<w:themeFontLang w:val="en-US" w:eastAsia="ja-JP"/>'))).toEqual([FIRST, "[MS Gothic 11 pt] 日本"]);
  expect(await lines(themed(""))).toEqual([FIRST, "日本"]);
  expect(await lines(word(body))).toEqual(["Words 日本", "日本"]);
});

it("a paragraph longer than a line of the folder goes on under its name, cut where a sentence ends, and is one paragraph still", async () => {
  const long = "Lots of 5,000 square feet or more pay the base fee plus $1.10 per 1,000 square feet. ".repeat(60).trimEnd();
  const s = await saved(file(p(long), p("End.")), written([/feet\.$/u, "yards."]));
  const was = (s.folder.before.get("body.md") ?? "").split("\n").filter((l) => l.includes("Lots"));
  expect(was.map((l) => [/^\{\w+\}\+? /u.exec(l)?.[0].replace(/\w+/u, "a"), l.length < 2000, l.endsWith(".")])).toEqual([["{a} ", true, true], ["{a}+ ", true, true], ["{a}+ ", true, true]]);
  const left = 60 - was.length;
  expect([s.problems, s.lines.length, s.xml().split("square feet.").length - 1, s.xml().split("square yards.").length - 1]).toEqual([[], 4, left, was.length]);
});

it("a sign opened and not closed, or a row without its last bar, holds back its line alone, which is given with what to write", async () => {
  const typed = ["See ⟦field REF", "Pay the <u>fee now", "Pay the fee</u> now", "See [the page](https://x", "- ⟨(c Lots", "As the note[^1 says", "Two *words* and *one", "| Duplex | $6.80"];
  for (const t of typed) {
    const r = await saved(file(p("One."), p("End.")), (all) => under("One.", t)(all).map((l) => l.replace("End.", "The end.")));
    const open = !t.startsWith("Two");
    expect([t, r.problems.map((x) => x.code), r.lines]).toEqual([t, open ? [t.startsWith("|") ? "line_unparsed" : "markup_unclosed"] : [], open ? ["One.", "The end."] : ["One.", t, "The end."]]);
  }
  expect((await saved(file(p("One."), p("End.")), under("One.", "| Duplex | $6.80"))).problems[0]?.instead).toBe("| Duplex | $6.80 |");
});
