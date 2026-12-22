// ao new <file.docx> --from <file.pdf>: words set bold among others are one bold run, the spaces between them with them,
// as a person who selects them and sets them bold makes; one in a heading that is not bold is bold in the Word file's
// heading; and signs the folder reads for its own stay the words they are. The pages are drawn by hand.
import { readFileSync } from "node:fs";
import { afterAll, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { drawnPdf, words } from "./testing/drawn-pdf.ts";
import { removeCopies, written } from "./testing/files.ts";

afterAll(removeCopies);

it("bold words among others are one bold run", async () => {
  const pdf = written(
    "oars.pdf",
    drawnPdf([
      [
        words(72, 80, "The oars are counted when the boat comes in,", "F 11"),
        words(72, 94, "and all eight of them", "B 11"),
        words(192, 94, "go back on the wall.", "F 11"),
      ],
    ]),
  );
  const docx = pdf.replace(/\.pdf$/u, ".docx");
  expect((await runAo(["new", docx, "--from", pdf], { PATH: "" })).exit).toBe(0);
  expect(readFileSync(`${docx}.ao/body.md`, "utf8").split("\n")[0]?.replace(/^\{\w+\} /u, "")).toBe(
    "The oars are counted when the boat comes in, **and all eight of them** go back on the wall.",
  );
}, 120_000);

/** The body's lines, without their anchors, of the Word file made from a page of these operators. */
async function linesOf(ops: readonly string[]): Promise<string[]> {
  const pdf = written("shed.pdf", drawnPdf([ops]));
  const docx = pdf.replace(/\.pdf$/u, ".docx");
  const out = await runAo(["new", docx, "--from", pdf], { PATH: "" });
  expect(out.exit, out.text).toBe(0);
  return readFileSync(`${docx}.ao/body.md`, "utf8").split("\n").map((l) => l.replace(/^\{\w+\} /u, ""));
}

it("a bold word of a heading that is not bold is bold, and the file is made", async () => {
  const body = [120, 134, 148].map((y, k) => words(72, y, `Peg ${k + 1} holds the nails, the hinges and the rope for the gate.`, "F 10"));
  const lines = await linesOf([words(72, 80, "Boards", "B 18"), words(140, 80, "kept in the shed", "F 18"), ...body]);
  expect(lines[0]).toMatch(/\*\*Boards\*\* kept in the shed$/u);
}, 120_000);

it("a line that starts with words in braces, or a sign of the folder's, is those words", async () => {
  const lines = await linesOf([
    words(72, 80, "The letter below is sent to each who lent a tool.", "F 11"),
    words(72, 120, "{name}, thank you for the ladder.", "F 11"),
    words(72, 160, "{+} marks a tool that came back early.", "F 11"),
  ]);
  expect(lines.slice(1, 3)).toEqual([
    expect.stringMatching(/\{name\}, thank you for the ladder\.$/u),
    expect.stringMatching(/\{\+\} marks a tool that came back early\.$/u),
  ]);
}, 120_000);
