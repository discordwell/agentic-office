// make, a new Word file: like another one, with none of its words, and plain, with the words given.
import { expect, test } from "vitest";
import { change, make, read, type MadeBase, type WordNew } from "../index.ts";
import { HEADING, ITEM, para, partOf, run, table, word } from "../testing/word.ts";

const NOW = new Date("2027-03-02T09:00:00Z");
async function made(ask: Omit<WordNew, "as">): Promise<MadeBase> {
  const r = await make({ as: "word", now: NOW, ...ask });
  if (!r.ok) throw new Error(JSON.stringify(r.refused));
  return r;
}
const texts = async (file: Uint8Array): Promise<string[]> => {
  const r = await read(file);
  if (!r.ok) throw new Error(r.refused[0]?.said);
  return r.lines.map((l) => l.text);
};
const width = (file: Uint8Array): string | undefined => /w:pgSz w:w="(\d+)"/u.exec(partOf(file))?.[1];

/** The words of each paragraph after its style, "{Caption} Table 1". */
const shown = (file: Uint8Array): string[] =>
  partOf(file).replace(/^[\s\S]*<w:body>/u, "").replace(/<w:instrText[^>]*>[^<]*<\/w:instrText>/gu, "").split("</w:p>").slice(0, -1)
    .map((p) => `${((style) => (style === undefined ? "" : `{${style}} `))(/<w:pStyle w:val="([^"]*)"/u.exec(p)?.[1])}${p.replace(/<[^>]*>/gu, "")}`);

test("a file like another one has its styles, heads and paper, none of its words, and the words given", async () => {
  const like = word(para(run("Rules"), { props: HEADING }) + para(run("Oars are dried"), { props: ITEM }) + table([["Boat"], ["Gig 4"]]), { header: para(run("Heron Yard")) });
  const file = (await made({ like, text: "# Fees\nA gig costs 27.\n1. Pay\n2. Row", author: "Tove Berg" })).file;
  expect(await texts(file)).toEqual(["# Fees", "A gig costs 27.", expect.stringContaining("Pay"), expect.stringContaining("Row"), expect.stringContaining("Heron Yard")]);
  expect(partOf(file, "/word/styles.xml")).toBe(partOf(like, "/word/styles.xml"));
  expect(partOf(file)).not.toMatch(/Rules|Gig 4|Oars/u);
  expect(partOf(file, "/docProps/core.xml")).toContain("Tove Berg");
});

test("a plain file has the paper and the language that its words or the caller name", async () => {
  expect(width((await made({})).file)).toBe("12240");
  const german = (await made({ text: "Das Boot liegt an der Mole und wird mit dem Kran in den Hafen gehoben, wenn die Flut nicht zu hoch ist." })).file;
  expect(width(german)).toBe("11906");
  expect(partOf(german, "/word/styles.xml")).toContain('w:lang w:val="de-DE"');
  expect(width((await made({ language: "en-GB", text: "Two boats." })).file)).toBe("11906");
  const r = await make({ as: "word", language: "no such one" });
  expect(r.ok ? "" : r.refused[0]?.code).toBe("no_language");
});

test("a letter's schedule on wide paper and its cover give no paper, and the font that most of its words have is the new file's", async () => {
  const georgia = (text: string): string => `<w:r><w:rPr><w:rFonts w:ascii="Georgia" w:hAnsi="Georgia"/><w:sz w:val="26"/></w:rPr><w:t xml:space="preserve">${text}</w:t></w:r>`;
  const upright = '<w:p><w:pPr><w:sectPr><w:pgSz w:w="11906" w:h="16838"/></w:sectPr></w:pPr></w:p>';
  const like = word(para(georgia("Dear Mrs Marlow")) + para(georgia("Thank you for your time on the telephone.")) + upright + para(run("Schedule")), { header: para(run("Heron Yard")) });
  const { file } = await made({ like, text: "Dear Mr Farrow" });
  expect(width(file)).toBe("11906");
  expect(partOf(file)).not.toContain("headerReference");
  expect(partOf(file, "/word/styles.xml")).toMatch(/w:default="1"(?:(?!<\/w:style>).)*w:ascii="Georgia"(?:(?!<\/w:style>).)*<w:sz w:val="26"/su);
});

test("notes, captions, references to them and a list of contents go in with the text", async () => {
  const { file } = await made({
    language: "en-GB",
    text: '# Contents\n⟦field TOC⟧\n# Meals\nThey rose, as ⟦field REF: "Table 1"⟧ shows,[^1] and will rise.[^e1]\n[Caption] Table ⟦field SEQ: "1"⟧: Meals\n| Club | Meals |\n| Lunch | 512 |\n# Boats\nSee ⟦field REF: "Table 2"⟧.\nTable ⟦field SEQ: "2"⟧. Boats[^2]\n[^1]: By **count**.\n[^2]: Hired ones too.\n[^e1]: So the cook says.',
  });
  const all = await texts(file);
  expect(all).toEqual(expect.arrayContaining(['They rose, as ⟦field REF: "Table 1"⟧ shows,[^1] and will rise.[^e1]', 'See ⟦field REF: "Table 2"⟧.', "[^1]: By **count**.", "[^2]: Hired ones too.", "[^e1]: So the cook says."]));
  expect(all.filter((t) => t.includes("SEQ"))).toEqual([expect.stringMatching(/^\[Caption.*Table ⟦field SEQ: "1"⟧: Meals$/u), expect.stringMatching(/^\[Caption.*Table ⟦field SEQ: "2"⟧\. Boats\[\^2\]$/u)]);
  const list = partOf(file);
  expect(list).toMatch(/TOC \\o/u);
  // The title over the list is no heading of the text, and no sign that held a place is left.
  expect(all.filter((t) => t.startsWith("# "))).toEqual(["# Meals", "# Boats"]);
  expect(list).not.toMatch(/[\uE000-\uF8FF]/u);
});

test("a note without words, words without a mark and a reference to no caption are refused by name", async () => {
  const code = async (text: string): Promise<string[]> => {
    const r = await make({ as: "word", text });
    return r.ok ? [] : r.refused.map((x) => x.code);
  };
  expect(await code("Cold.[^1]")).toEqual(["note_without_words"]);
  expect(await code("Cold.\n[^1]: By count.")).toEqual(["note_without_mark"]);
  expect(await code('As ⟦field REF: "Table 1"⟧ shows.')).toEqual(["no_such_caption"]);
  expect(await code("Cold.[^1]\n[^1]: By count.\n[^1]: By eye.")).toEqual(["note_twice"]);
});

test("a place to fill in stands at the start of a line and of a cell, and a look there is a look", async () => {
  const { file } = await made({ language: "en-GB", text: "[Name]\n[Date]\n[x] Bill to me\n[Quote] So it is\n| Boat | Fee |\n| [Boat] | [Fee] |" });
  const all = await texts(file);
  expect(all.slice(0, 4)).toEqual(["\\[Name]", "\\[Date]", "\\[x] Bill to me", "[Quote] So it is"]);
  expect(all).toContain("| \\[Boat] | \\[Fee] |");
  const filled = await make({ as: "word", fill: file, values: { Name: "Ann Lark", Date: "3 March", Boat: "Heron", Fee: "27" } });
  expect(filled.ok && filled.open.map((o) => o.name)).toEqual([]);
});

test("the font and size are those of the letter's own words, of Chinese ones too, and not of small print behind it", async () => {
  const words = (text: string, font: string, size: number): string => para(`<w:r><w:rPr><w:rFonts w:ascii="${font}" w:hAnsi="${font}" w:eastAsia="KaiTi"/><w:sz w:val="${size}"/></w:rPr><w:t>${text}</w:t></w:r>`);
  const usual = async (like: Uint8Array): Promise<string> => /<w:style [^>]*w:default="1"[\s\S]*?<\/w:style>/u.exec(partOf((await made({ like, text: "Hello" })).file, "/word/styles.xml"))?.[0] ?? "";
  const ends = '<w:p><w:pPr><w:sectPr><w:pgSz w:w="11906" w:h="16838"/></w:sectPr></w:pPr></w:p>';
  const letter = "The boats are hired by the day and brought back to the slip before dusk. ".repeat(6);
  const terms = await usual(word(words(letter, "Georgia", 24) + ends + words(letter.repeat(5), "Arial", 14)));
  expect(terms).toMatch(/w:ascii="Georgia".*<w:sz w:val="24"/su);
  expect(await usual(word(words("我们的船每天出租。".repeat(9), "Georgia", 24)))).toMatch(/w:ascii="Georgia".*w:eastAsia="KaiTi"/su);
});

test("places one after another, a box to tick, and places that a note or a caption begins with stay as words", async () => {
  const { file } = await made({ language: "en-GB", text: '[Title] [Surname]\n- [ ] Sign the form\n- [x] Pay[^1]\nTable ⟦field SEQ: "1"⟧: [Client] fees\n| a |\n[^1]: [Client] pays.' });
  expect(shown(file).slice(0, 4)).toEqual(["[Title] [Surname]", expect.stringMatching(/\[ \] Sign the form$/u), expect.stringMatching(/\[x\] Pay$/u), "{Caption} Table 1: [Client] fees"]);
  expect(partOf(file, "/word/footnotes.xml")).toContain("[Client] pays.");
});

test("a caption reads as it is written, and a reference that cannot follow one is said", async () => {
  const seq = (n: number): string => `⟦field SEQ: "${n}"⟧`;
  const { file, notes } = await made({ language: "en-GB", text: `Figure ${seq(1)}\nx\nExhibit 4-${seq(1)}: Plan\n表${seq(1)} 价格\n见⟦field REF: "表1"⟧。\nSee ⟦field REF: "Figure 1"⟧.` });
  expect(shown(file).slice(0, 5)).toEqual(["{Caption} Figure 1", "x", "{Caption} Exhibit 4-1: Plan", "{Caption} 表1 价格", "见表1。"]);
  expect(partOf(file).match(/ REF _Ref/gu)).toHaveLength(1);
  expect(notes).toMatchObject([{ code: "part_left", said: expect.stringContaining('"表1" stands there as words') }]);
});

test("a heading over a list of contents is its title where it says so, and an entry of it where it does not", async () => {
  const headings = async (text: string): Promise<string[]> => shown((await made({ language: "en-GB", text })).file).filter((p) => /^\{(?:TOC)?Heading/u.test(p));
  expect(await headings("# Offer\n⟦field TOC⟧\n# Fees\nx")).toEqual(["{Heading1} Offer", "{Heading1} Fees"]);
  expect(await headings("## Contents\n\n⟦field TOC⟧\n\n# Fees\nx")).toEqual(["{TOCHeading} Contents", "{Heading1} Fees"]);
});

test("a note has any name, stands right after a link too, and a sign of the text's own stays", async () => {
  const { file } = await made({ language: "en-GB", text: "See [our terms](https://x.example)[^my-note] and [^example] \uE000.\n[^my-note]: Of May.\n[^example]: As one." });
  expect(await texts(file)).toEqual([expect.stringMatching(/^See .*\(https:\/\/x\.example\).*\[\^1\] and \[\^2\] \uE000\.$/u), "[^1]: Of May.", "[^2]: As one."]);
});

test("a paragraph with more letters than a call takes arguments is written, and made short again", async () => {
  const long = Array.from({ length: 50_000 }, (_, k) => k.toString(36)).join(" ");
  const { file } = await made({ language: "en-GB", text: long });
  expect((await texts(file))[0] === long).toBe(true);
  const seen = await read(file);
  const short = await change(file, [{ line: (seen.ok && seen.lines[0]?.line) || "", text: "Short." }], { author: "Ann Teal", now: NOW });
  expect(short.ok && (await texts(short.file))).toEqual(["Short."]);
});

test("headings and lines that are a number alone stay words, in a new file and in new lines of an open one", async () => {
  const lines = ["Terms", "# Part 1", "The slip is shut.", "# Part 2", "# Part 3 Fees", "1.1", "1.2", "Signed"];
  const { file } = await made({ language: "en-GB", text: lines.join("\n") });
  expect(await texts(file)).toEqual(lines);
  const first = await read(file);
  const more = await change(file, [{ after: (first.ok && first.lines[0]?.line) || "", text: "# Article 1\nOars are dried.\n# Article 2" }], { author: "Ann Teal", now: NOW });
  expect(more.ok && (await texts(more.file)).slice(1, 4)).toEqual(["# Article 1", "Oars are dried.", "# Article 2"]);
});
