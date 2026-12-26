// ao check on a letter, or a text about a person, that a script wrote anew for somebody else: what still speaks to or of
// the one before.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies } from "./testing/files.ts";
import { para } from "./testing/toc.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const file = (lines: readonly string[]): string => wordFile("Letter.docx", lines.map((l) => para(l)).join(""));
async function said(now: readonly string[], old: readonly string[]): Promise<string[]> {
  const { text } = await runAo(["check", file(now), "--against", file(old)], { PATH: "" });
  return text.split("\n").filter((l) => l.startsWith("- "));
}
const letter = (address: readonly string[], greeting: string, close = "Yours sincerely,"): string[] => [
  ...address,
  "The harbour office",
  greeting,
  "We can offer you a berth at the long quay from the summer on.",
  "Please sign the form and send it back.",
  close,
  "Ines Ode",
];
const AGREE = "Make the two agree, or, if these words are meant to stay, name it in your reply.";

it("names a greeting to somebody else than the address names, whichever of the two was changed", async () => {
  const old = letter(["Ms Tove Berg", "4 Quay Lane"], "Dear Ms Berg,");
  expect(await said(letter(["Mr Per Strand", "9 Oar Street"], "Dear Ms Berg,"), old)).toEqual([
    `- the text ("Dear Ms Berg,"): "Dear Ms Berg" greets somebody else than the address above it names, "Mr Per Strand". ${AGREE}`,
  ]);
  expect(await said(letter(["Ms Tove Berg", "4 Quay Lane"], "Dear Mr Strand,"), old)).toEqual([expect.stringContaining('greets somebody else than the address above it names, "Ms Tove Berg"')]);
  expect(await said(letter(["Per Strand", "9 Oar Street"], "Dear Tove,"), letter(["Tove Berg", "4 Quay Lane"], "Dear Tove,"))).toEqual([expect.stringContaining('"Dear Tove" greets somebody else')]);
});

it("names another title over the letter than under it, and a close that does not go with the greeting", async () => {
  expect(await said(letter(["Mr Per Strand", "4 Quay Lane"], "Dear Ms Strand,"), letter(["Ms Tove Berg", "4 Quay Lane"], "Dear Ms Berg,"))).toEqual([
    `- the text ("Dear Ms Strand,"): "Dear Ms Strand" stands under "Mr Per Strand". ${AGREE}`,
  ]);
  expect(await said(letter(["Ms Tove Berg"], "Dear Ms Berg,", "Yours faithfully,"), letter(["Quay Club"], "Dear Madam or Sir,", "Yours faithfully,"))).toEqual([
    expect.stringContaining('"Yours faithfully" is the close of a letter that greets nobody by name, and this one greets "Ms Berg"'),
  ]);
});

it("names what is still said of a woman where a man is named now", async () => {
  expect(await said(["Berths", "Mr Strand has paid her dues, and she keeps berth 14."], ["Berths", "Ms Berg has paid her dues, and she keeps berth 14."])).toEqual([
    '- the text ("Mr Strand has paid her dues, and she keeps berth 14."): "her" was said of Ms Berg, and the text names Mr Strand there now; so was "she". Make the words agree with the one who is named now, or, if they speak of somebody else, leave them.',
  ]);
});

it("names a sign of a table that the key does not explain", async () => {
  const cell = (words: string): string => `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr>${para(words)}</w:tc>`;
  const jobs = (who: string): string => wordFile("Jobs.docx", `${para("Who does what")}<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>${[["Job", "Who"], ["Oil the gate", who], ["Tar the slip", "ML"]].map((r) => `<w:tr>${r.map(cell).join("")}</w:tr>`).join("")}</w:tbl>${para("TB: Tove Berg, ML: Marta Lind")}`);
  const of = async (now: string): Promise<string[]> => (await runAo(["check", now, "--against", jobs("TB")], { PATH: "" })).text.split("\n").filter((l) => l.includes("the key"));
  expect(await of(jobs("PS"))).toEqual(['- a table\'s row ("Oil the gate | PS"): "PS" is not in the key, which explains "TB", "ML". Explain it in the key, or, where nobody said what it stands for, name it in your reply.']);
  expect(await of(jobs("ML"))).toEqual([]);
});

it("names a second page's head that names the one before, and not the writer's own, which has the same town", async () => {
  const paged = (name: string, address: string, head: string): string => wordFile("Letter.docx", letter([address], `Dear ${name},`).map((l) => para(l)).join(""), para(head));
  const at = async (address: string, head: string): Promise<string[]> => {
    const { text } = await runAo(["check", paged("Mr Strand", address, head), "--against", paged("Ms Berg", "Ms Tove Berg 4 Quay Lane Ternwick", head)], { PATH: "" });
    return text.split("\n").filter((l) => l.includes("the letter went to before"));
  };
  expect(await at("Mr Per Strand 9 Oar Street Heronby", "To Ms Tove Berg")).toEqual([expect.stringContaining('names the one the letter went to before, and its address names "Mr Per Strand 9 Oar Street Heronby"')]);
  expect(await at("Mr Per Strand 9 Oar Street Heronby", "The harbour office, Ternwick")).toEqual([]);
});

it("says nothing of a letter written anew as a whole, of one to nobody by name, or of a text that names both", async () => {
  const old = letter(["Ms Tove Berg", "4 Quay Lane"], "Dear Ms Berg,");
  expect(await said(letter(["Mr Per Strand", "9 Oar Street"], "Dear Mr Strand,"), old)).toEqual([]);
  expect(await said(letter(["Ms Tove Berg", "Secretary"], "Dear members,"), old)).toEqual([]);
  // The company in the address, and its secretary in the greeting.
  expect(await said(letter(["Quay Club", "4 Quay Lane"], "Dear Ms Berg,"), old)).toEqual([]);
  expect(await said(["Berths", "Mr Strand has paid for Ms Berg, and she keeps berth 14."], ["Berths", "Ms Lind has paid for Ms Berg, and she keeps berth 14."])).toEqual([]);
});
