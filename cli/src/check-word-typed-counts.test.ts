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

it("names captions so", async () => {
  expect(await counts(captions("Table 1: Sails", "Table 2: Ropes", "Table 2: Blocks"))).toEqual([
    '- the captions of each Table: two in a row have the number 2, "Table 2: Ropes" and "Table 2: Blocks". Number them on in their order, and what the text refers to with them.',
  ]);
});

it("says nothing of a count that starts late or anew, of chapters' own, of one that stood so, or of what a pending change strikes", async () => {
  expect(await counts(heads("3. Washing", "4. Mending", "5. Drying"))).toEqual([]);
  expect(await counts(heads("1. Washing", "2. Mending", "1. Ropes", "2. Blocks", "3. Tar"))).toEqual([]);
  expect(await counts(captions("Table 2-1: Sails", "Table 2-2: Ropes", "Table 3-1: Blocks"))).toEqual([]);
  expect(await counts(heads("1. Washing", "2. Mending", "4. Folding", "5. Tar"), heads("1. Washing", "2. Mending", "4. Folding"))).toEqual([]);
  const struck = heads("1. Washing", "2. Mending", "3. Drying", "4. Folding");
  const pending = wordFile("Loft.docx", `${styled("Heading1", "1. Washing")}${styled("Heading1", "2. Mending")}<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:del w:id="7" w:author="Ines Ode" w:date="2026-05-04T09:00:00Z"><w:r><w:delText>3. Drying</w:delText></w:r></w:del></w:p>${styled("Heading1", "4. Folding")}`);
  expect(await counts(pending, struck)).toEqual([]);
});
