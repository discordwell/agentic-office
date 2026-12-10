// What a PDF's folder tells a model about a note's words, once, in README.md or notes.md as ao open lays them out: a
// note's text is never cut to fit, and a note that asks for a change reads without its page, as in a list of
// comments: it names the section, quotes the words and gives the new text. A size it gives as a form, never a value
// a model would copy as a design.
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

it("says once that a note asking for a change names the section, quotes the words and gives the new text", async () => {
  const text = await guide();
  expect(times(text, /asking for a change stands alone/gu)).toBe(1);
  expect(text).toMatch(/names the section, quotes the words, gives the new text/u);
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
