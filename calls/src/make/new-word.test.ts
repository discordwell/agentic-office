// make, a new Word file: like another one, with none of its words, and plain, with the words given.
import { expect, test } from "vitest";
import { make, read, type MadeBase, type WordNew } from "../index.ts";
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
});

test("a place to fill in stands at the start of a line and of a cell, and a look there is a look", async () => {
  const { file } = await made({ language: "en-GB", text: "[Name]\n[Date]\n[x] Bill to me\n[Quote] So it is\n| Boat | Fee |\n| [Boat] | [Fee] |" });
  const all = await texts(file);
  expect(all.slice(0, 4)).toEqual(["\\[Name]", "\\[Date]", "\\[x] Bill to me", "[Quote] So it is"]);
  expect(all).toContain("| \\[Boat] | \\[Fee] |");
  const filled = await make({ as: "word", fill: file, values: { Name: "Ann Lark", Date: "3 March", Boat: "Heron", Fee: "27" } });
  expect(filled.ok && filled.open.map((o) => o.name)).toEqual([]);
});
