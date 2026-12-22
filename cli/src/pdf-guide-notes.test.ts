// What a PDF's folder tells a model about a note's words, once, in README.md or notes.md as ao open lays them out: a
// note's text is never cut to fit, and a note that asks for a change reads without its page, as in a list of
// comments: it names the section, quotes the words and gives the new text. Words the request gives for a note go in
// it whole. All of a review's notes are printed or none is, so no reader of the paper takes some of them for all. A
// stamp's kinds are named in general words, and its size as a form, never a value a model would copy as a design.
import { readFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { addNotes, letterPage } from "./testing/pdf-written.ts";

afterEach(removeCopies);

async function opened(): Promise<string> {
  const file = written(
    "Quorvane.pdf",
    letterPage(["0 g BT /F1 10 Tf 72 700 Td (1.1 Quorvane opening times) Tj ET"]),
  );
  expect((await runAo(["open", file], {})).exit).toBe(0);
  return file;
}

async function guide(): Promise<string> {
  const file = await opened();
  return ["README.md", "notes.md"]
    .map((f) => readFileSync(join(`${file}.ao`, f), "utf8"))
    .join("\n");
}

const times = (text: string, re: RegExp): number => [...text.matchAll(re)].length;

it("says once that a note's text is never cut to fit", async () => {
  expect(times(await guide(), /never cut to fit/gu)).toBe(1);
});

it("says once that all the notes of a review are printed or none, and what each way is for", async () => {
  const text = (await guide()).replace(/\n# /gu, " ");
  expect(times(text, /Print all of a review's notes or none/gu)).toBe(1);
  expect(text).toMatch(/`printed ` before a note prints it beside what it marks, for pages read on paper/u);
  expect(text).toMatch(/A highlight's or icon's text pops up on screen only\./u);
});

it("says once that a note asking for a change names the section, quotes the words and gives the new text", async () => {
  const text = await guide();
  expect(times(text, /asking for a change stands alone/gu)).toBe(1);
  expect(text).toMatch(/names the section, quotes the words, gives the new text/u);
});

it("says once that the request's own words for a note go in it whole, any words of the model's only before them", async () => {
  const text = await guide();
  expect(times(text, /Words the request gives for a note go in it whole/gu)).toBe(1);
  expect(text).toMatch(/yours may come before them, never in their place/u);
});

it("names what a stamp prints in general words, a running number with a prefix, and no one trade's word for it", async () => {
  const text = await guide();
  expect(text).toMatch(/`stamp` lines print page numbers, prefixed running numbers or a legend/u);
  expect(text).not.toMatch(/Bates/u);
});

/** README.md's length for this file, in characters, as it was before the stamp line took general words. */
const CAP = 1247;

it("keeps README.md at or under its length: a model reads it whole at every open", async () => {
  const file = await opened();
  expect(readFileSync(join(`${file}.ao`, "README.md"), "utf8").length).toBeLessThanOrEqual(CAP);
});

it("gives a stamp's size as a form, in notes.md and in the refusal of a stamp line it cannot read", async () => {
  const file = await opened();
  const head = readFileSync(join(`${file}.ao`, "notes.md"), "utf8")
    .split("\n")
    .filter((l) => l.startsWith("#"))
    .join("\n");
  addNotes(file, ["stamp pages 1 somewhere: DRAFT"]);
  const said = (await runAo(["save", file], {})).text;
  const refusal = /a stamp line is [^\n]*/u.exec(said)?.[0] ?? "";
  expect(refusal).not.toBe("");
  const size = /\d+(?:\.\d+)? ?pt\b/u;
  expect({ head: size.test(head), refusal: size.test(refusal) }).toEqual({
    head: false,
    refusal: false,
  });
  expect(head).toMatch(/`, N pt` sets its size/u);
});
