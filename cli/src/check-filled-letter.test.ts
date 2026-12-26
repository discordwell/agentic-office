// A letter filled in from a template of merge fields: ao check says of neither its fields nor the date that filled itself
// in that they are gone, as a letter that is sent keeps the day it was written on. A template that is still one keeps both.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies } from "./testing/files.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const run = (t: string): string => `<w:r><w:t xml:space="preserve">${t}</w:t></w:r>`;
const mark = (type: string): string => `<w:r><w:fldChar w:fldCharType="${type}"/></w:r>`;
const field = (code: string, shows: string): string =>
  `${mark("begin")}<w:r><w:instrText xml:space="preserve"> ${code} </w:instrText></w:r>${mark("separate")}${run(shows)}${mark("end")}`;
const para = (runs: string): string => `<w:p>${runs}</w:p>`;
const DAY = field('DATE \\@ "d MMMM yyyy"', "14 May 2031");
const letter = (name: string, day: string, who: string, header?: string): string =>
  wordFile(name, [day, `${run("Dear ")}${who}${run(",")}`, run("We would like to meet you on the first Monday in June."), run("Yours sincerely,")].map(para).join(""), header === undefined ? undefined : para(header));

const gone = async (old: string, now: string): Promise<string[]> => {
  const { text } = await runAo(["check", now, "--against", old], { PATH: "" });
  return text.split("\n").filter((l) => l.includes("gone"));
};

it("says nothing of the fields and the day of a letter that was filled in, and names the day a template lost", async () => {
  const template = letter("Invitation template.docx", DAY, field("MERGEFIELD FirstName", "«FirstName»"));
  expect(await gone(template, letter("Invitation to Ysanne.docx", run("2 June 2031"), run("Ysanne")))).toEqual([]);
  // The number at the head of each page may stand in its field still, and show the reader's.
  const headed = letter("Invitation template.docx", DAY, field("MERGEFIELD FirstName", "«FirstName»"), field("MERGEFIELD Ref", "«Ref»"));
  expect(await gone(headed, letter("Invitation to Ysanne.docx", run("2 June 2031"), run("Ysanne"), field("MERGEFIELD Ref", "T-17")))).toEqual([]);
  expect(await gone(template, letter("Invitation template.docx", run("2 June 2031"), field("MERGEFIELD FirstName", "«FirstName»")))).toEqual([
    expect.stringContaining('the date that fills itself in "14 May 2031"'),
  ]);
  expect(await gone(letter("Letter.docx", DAY, run("Ysanne")), letter("Letter.docx", run("2 June 2031"), run("Ysanne")))).toEqual([
    expect.stringContaining('the date that fills itself in "14 May 2031"'),
  ]);
});
