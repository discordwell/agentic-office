// What a script takes out of a Word file's text, a picture, a comment, a footnote, may stay in the file, where nobody
// sees it and anybody can read it. ao check names it, unless it stood there unused before.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { copied, removeCopies } from "./testing/files.ts";
import { pictureWord } from "./testing/printed-pictures.ts";
import { editStyles, withComments, wordFile, wordFileWithParts } from "./testing/word.ts";

afterEach(removeCopies);

/** The start of a PNG of 800 by 600 pixels, which tells its size. */
const PNG = Uint8Array.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a, 0, 0, 0, 13, 0x49, 0x48, 0x44, 0x52, 0, 0, 3, 32, 0, 0, 2, 88, 0, 0, 0, 0, 0, 0, 0, 0, 0]);
const pier = (): string => pictureWord("Pier.docx", "The pier at dusk.", [{ name: "pier.png", bytes: PNG }], [200, 150]);
const inText = (file: string, edit: (xml: string) => string): void => editStyles(file, edit, "/word/document.xml");
async function said(now: string, old: string): Promise<string[]> {
  const { text } = await runAo(["check", now, "--against", old], { PATH: "" });
  return text.split("\n").filter((l) => l.startsWith("- "));
}

it("ao check names a picture and a comment taken out of the text and not out of the file, with what takes them out", async () => {
  const old = pier();
  const now = copied(old, "now.docx");
  inText(now, (xml) => xml.replace(/<w:drawing>[\s\S]*<\/w:drawing>/u, ""));
  expect(await said(now, old)).toEqual([expect.stringMatching(/^- the file: the picture "A swatch".* still in the file.*`doc\.part\.drop_rel\("\w+"\)`, then save\)\.$/u)]);

  const on = '<w:commentRangeStart w:id="7"/><w:r><w:t>Rent is due in March.</w:t></w:r><w:commentRangeEnd w:id="7"/><w:r><w:commentReference w:id="7"/></w:r>';
  const noted = wordFile("Rent.docx", `<w:p>${on}</w:p>`);
  withComments(noted, '<w:comment w:id="7" w:author="Ines Tolvard" w:date="2026-11-20T09:00:00Z"><w:p><w:r><w:t>He pays late.</w:t></w:r></w:p></w:comment>');
  const plain = copied(noted, "plain.docx");
  inText(plain, (xml) => xml.replaceAll(/<w:commentRange\w+ w:id="7"\/>|<w:r><w:commentReference w:id="7"\/><\/w:r>/gu, ""));
  expect(await said(plain, noted)).toEqual([expect.stringMatching(/^- the file: the comment "He pays late\.".* still in the file.*doc\.comments\.get\(7\)/u)]);
});

it("ao check says nothing of a picture that stood in the file unused before", async () => {
  const old = pier();
  inText(old, (xml) => xml.replace(/<w:drawing>[\s\S]*<\/w:drawing>/u, ""));
  const now = copied(old, "now.docx");
  inText(now, (xml) => xml.replace("dusk", "dawn"));
  expect((await said(now, old)).filter((l) => l.includes("still in the file"))).toEqual([]);
});

it("ao check names a person cut out of a sentence whom the file's properties still name, and not one whose paragraph went", async () => {
  const para = (text: string): string => `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>`;
  const old = wordFile("Statement.docx", para("Lamps on the slip") + para("On 3 March Petra Sandoe left the slip without a lamp."), undefined, "Statement of Petra Sandoe", { author: "Petra Sandoe" });
  const now = copied(old, "now.docx");
  inText(now, (xml) => xml.replace("Petra Sandoe", "the foreman"));
  expect(await said(now, old)).toEqual([expect.stringMatching(/^- the file: its properties still name "Petra Sandoe" \(author and title\).*core_properties\.author = ""` and `doc\.core_properties\.title = "Lamps on the slip"`/u)]);
  inText(now, (xml) => xml.replace(para("On 3 March the foreman left the slip without a lamp."), para("Ask at the office for a lamp.")));
  expect((await said(now, old)).filter((l) => l.includes("properties"))).toEqual([]);
});

it("ao check says nothing of a template's footer that each letter has a copy of with its own data in it, and names one that nobody sees any more", async () => {
  const para = (text: string): string => `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>`;
  const foot = (k: number, words: string) => ({ kind: "footer" as const, id: `rIdF${k}`, file: `footer${k}.xml`, blocks: para(words) });
  const sect = (k: number): string => `<w:sectPr><w:footerReference w:type="default" r:id="rIdF${k}"/><w:pgSz w:w="11906" w:h="16838"/></w:sectPr>`;
  const old = wordFileWithParts("Letter.docx", para("Your boat has a place in the loft.") + sect(1), [foot(1, "The loft is open to all. Berth «Berth»")]);
  const letters = (...feet: [string, string]): string =>
    wordFileWithParts("Letters.docx", `${para("Your boat has a place in the loft.")}<w:p><w:pPr>${sect(2)}</w:pPr></w:p>${para("Your boat has a place in the loft.")}${sect(3)}`, [foot(1, "The loft is open to all. Berth «Berth»"), foot(2, feet[0]), foot(3, feet[1])]);
  const left = async (now: string): Promise<string[]> => (await said(now, old)).filter((l) => l.includes("still in the file"));
  expect(await left(letters("The loft is open to all. Berth 12", "The loft is open to all. Berth 14"))).toEqual([]);
  expect(await left(letters("Berth 12", "Berth 14"))).toEqual([expect.stringContaining(`the words "The loft is open to all. Berth «Berth»" of a page's foot are on no page now`)]);
});
