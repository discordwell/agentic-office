// ao check on a sentence that sends its reader to a table or figure of a number that no caption of the file has.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies } from "./testing/files.ts";
import { fld, para, run } from "./testing/toc.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

async function lost(now: string, ...old: string[]): Promise<string[]> {
  const { text } = await runAo(["check", now, ...old.flatMap((o) => ["--against", o])], { PATH: "" });
  return text.split("\n").filter((l) => l.startsWith("- ") && l.includes("caption"));
}
const loft = (...lines: readonly string[]): string => wordFile("Loft.docx", lines.map((l) => para(l)).join(""));
const [ROPES, SAILS] = ["Table 1: Ropes", "Table 2: Sails"];

it("names the sentence, in a new file and where a change took the caption away", async () => {
  const LOST = '- "The sizes are in Table 2 below.": the file has no caption "Table 2", only Table 1. Put right the number there, or say in your reply where Table 2 is.';
  expect(await lost(loft(ROPES, "The sizes are in Table 2 below."))).toEqual([LOST]);
  expect(await lost(loft(ROPES, "The sizes are in Table 2 below."), loft(ROPES, SAILS, "The sizes are in Table 2 below."))).toEqual([LOST]);
});

it("says nothing of a caption that is there, of another paper's table, of a file without captions, or of what stood so", async () => {
  expect(await lost(loft(ROPES, SAILS, "The sizes are in Table 2 below."))).toEqual([]);
  expect(await lost(loft(ROPES, "The sizes are in Table 2 of the guide, and in Table 4-2.", "See the maker's Table 7, or Eurocode 3 Table 9."))).toEqual([]);
  expect(await lost(loft("The sizes are in Table 2 below."))).toEqual([]);
  expect(await lost(loft("The sizes are in Table 2 below.", "Table 9: Tar"), loft("The sizes are in Table 2 below."))).toEqual([]);
  const counted = `<w:p>${run("Table ")}${fld("begin")}<w:r><w:instrText xml:space="preserve"> SEQ Table </w:instrText></w:r>${fld("end")}${run(": Sails")}</w:p>`;
  expect(await lost(wordFile("Loft.docx", `${para(ROPES)}${counted}${para("The sizes are in Table 2 below.")}`))).toEqual([]);
  expect(await lost(loft(ROPES, "Tar.", "The sizes are in Table 2 below."), loft(ROPES, "The sizes are in Table 2 below."))).toEqual([]);
});

it("says nothing of a table that the sentence gives after the name of another text, and names one of its own", async () => {
  expect(await lost(loft(ROPES, "We took the sizes from the handbook that came with the sails (Table 2)."))).toEqual([]);
  expect(await lost(loft(ROPES, "This guide gives the sizes of the sails (Table 2)."))).toHaveLength(1);
  expect(await lost(loft(ROPES, "As the handbook says, the sails are small, and their sizes are in Table 2."))).toHaveLength(1);
});
