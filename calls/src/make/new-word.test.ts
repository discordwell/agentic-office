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
