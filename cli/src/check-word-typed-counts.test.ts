// ao check on headings and captions with typed numbers that say one twice or leave one out.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies } from "./testing/files.ts";
import { para } from "./testing/toc.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

async function counts(now: string, ...old: string[]): Promise<string[]> {
  const { text } = await runAo(["check", now, ...old.flatMap((o) => ["--against", o])], { PATH: "" });
  return text.split("\n").filter((l) => l.startsWith("- ") && /[Nn]umber/u.test(l));
}
const styled = (style: string, words: string): string => para(words).replace("<w:p>", `<w:p><w:pPr><w:pStyle w:val="${style}"/></w:pPr>`);
const heads = (...all: readonly string[]): string => wordFile("Loft.docx", all.map((h) => styled("Heading1", h) + para("The sails hang from the beam until they are dry.")).join(""));
const captions = (...all: readonly string[]): string => wordFile("Loft.docx", all.map((c) => styled("Caption", c) + para("The sails hang from the beam until they are dry.")).join(""));

it("names two headings of one number, and one that is left out where a part was taken out", async () => {
  const TWICE = '- the headings: two in a row have the number 2, "2. Mending" and "2. Drying". Number them on in their order, and what the text refers to with them.';
  expect(await counts(heads("1. Washing", "2. Mending", "2. Drying", "3. Folding"))).toEqual([TWICE]);
  const [was, now] = [heads("1. Washing", "2. Mending", "3. Drying", "4. Folding"), heads("1. Washing", "2. Mending", "4. Folding")];
  expect(await counts(now, was)).toEqual([
    '- the headings: "4. Folding" comes after "2. Mending", with no 3 between them. Number them on in their order, and what the text refers to with them, or say in your reply that they stay as they are.',
  ]);
});

it("names headings that count behind a word of their own so, by letters too", async () => {
  const [was, now] = [heads("Loft", "Appendix A: Sails", "Appendix B: Ropes"), heads("Loft", "Appendix A: Sails", "Appendix B: Tar", "Appendix B: Ropes")];
  expect((await runAo(["check", now, "--against", was], { PATH: "" })).text).toContain(
    '- the headings of each Appendix: two in a row have the letter B, "Appendix B: Tar" and "Appendix B: Ropes". Letter them on in their order, and what the text refers to with them.',
  );
  expect((await runAo(["check", heads("Loft", "Appendix A: Sails", "Appendix C: Ropes")], { PATH: "" })).text).toContain('"Appendix C: Ropes" comes after "Appendix A: Sails", with no B between them. Letter them on');
  expect(await counts(heads("Step 1: Wash", "Step 2: Dry", "Step 4: Fold"))).toEqual([expect.stringContaining('the headings of each Step: "Step 4: Fold" comes after "Step 2: Dry", with no 3 between them.')]);
  expect(await counts(heads("Loft", "Appendix A: Sails", "Appendix B: Ropes", "Step 2: Dry", "Step 4: Fold"))).toEqual([]);
});

it("names captions so", async () => {
  expect(await counts(captions("Table 1: Sails", "Table 2: Ropes", "Table 2: Blocks"))).toEqual([
    '- the captions of each Table: two in a row have the number 2, "Table 2: Ropes" and "Table 2: Blocks". Number them on in their order, and what the text refers to with them.',
  ]);
});

it("says nothing of a count that starts late or anew, of chapters' own, of one that stood so, or of what a pending change strikes", async () => {
  expect(await counts(heads("3. Washing", "4. Mending", "5. Drying"))).toEqual([]);
  expect(await counts(heads("1. Washing", "2. Mending", "1. Ropes", "2. Blocks", "3. Tar"))).toEqual([]);
  expect(await counts(heads("1. Washing", "2. Mending", "3. (not used)", "4. Folding"), heads("1. Washing", "2. Mending", "3. Drying", "4. Folding"))).toEqual([]);
  expect(await counts(captions("Table 2-1: Sails", "Table 2-2: Ropes", "Table 3-1: Blocks"))).toEqual([]);
  expect(await counts(heads("1. Washing", "2. Mending", "4. Folding", "5. Tar"), heads("1. Washing", "2. Mending", "4. Folding"))).toEqual([]);
  const struck = heads("1. Washing", "2. Mending", "3. Drying", "4. Folding");
  const pending = wordFile("Loft.docx", `${styled("Heading1", "1. Washing")}${styled("Heading1", "2. Mending")}<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:del w:id="7" w:author="Ines Ode" w:date="2026-05-04T09:00:00Z"><w:r><w:delText>3. Drying</w:delText></w:r></w:del></w:p>${styled("Heading1", "4. Folding")}`);
  expect(await counts(pending, struck)).toEqual([]);
});

it("reads a short bold line with a typed number as a heading where no heading of the file has one", async () => {
  const bold = (words: string): string => para(words).replace("<w:r>", "<w:r><w:rPr><w:b/></w:rPr>");
  const loft = (under: string, ...all: readonly string[]): string => wordFile("Loft.docx", all.map((h) => bold(h) + para(`${h.includes("Mending") ? under : "The sails hang from the beam"} until all of them are dry and folded.`)).join(""));
  const [was, twice] = [loft("They wait", "1. Washing", "2. Mending", "3. Drying"), loft("They wait", "1. Washing", "2. Mending", "3. Tarring", "3. Drying")];
  expect(await counts(twice, was)).toEqual([
    '- the headings: two in a row have the number 3, "3. Tarring" and "3. Drying". Number them on in their order, and what the text refers to with them.',
  ]);
  const cited = "They wait, as section 3 says,";
  expect(await counts(loft(cited, "1. Washing", "2. Mending", "3. Tarring", "4. Drying"), loft(cited, "1. Washing", "2. Mending", "3. Drying"))).toEqual([
    expect.stringContaining('"section 3" names "Drying", which has another number now. Write "section 4" there.'),
  ]);
  // A heading of many words counts with the others.
  const long = "3. Drying what the boats brought in before the rain set in over the lower harbour wall";
  expect(await counts(loft("They wait", "1. Washing", "2. Mending", long, "4. Folding", "5. Tarring"))).toEqual([]);
  // The questions of a list, with no text of their own under them.
  const asked = (...all: readonly string[]): string => wordFile("Loft.docx", all.map(bold).join("") + para("Write to the loft before the end of the week, please."));
  expect(await counts(asked("1. Who washes", "2. Who mends", "2. Who tars", "3. Who dries"))).toEqual([]);
});
