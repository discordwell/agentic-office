// A sentence deleted with its note while other notes come after it: Word numbers those anew, so the note after takes the
// number of the one that went. The save is taken, tracked or not, and its receipt names the note that went.
import { readFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies } from "./testing/files.ts";
import { noteRef, wordMadeFile } from "./testing/word-notes.ts";

afterEach(removeCopies);

const run = (words: string): string => `<w:r><w:t xml:space="preserve">${words}</w:t></w:r>`;
const mill = (frost = `${run("The race froze twice.")}${noteRef("footnote", 2)}`): string =>
  wordMadeFile(
    "Mill history.docx",
    [
      `<w:p>${run("The wheel turned in spring.")}${noteRef("footnote", 1)}</w:p>`,
      `<w:p>${frost}${run(" The miller kept bees.")}${noteRef("footnote", 3)}</w:p>`,
      `<w:p>${run("The stones came by barge.")}${noteRef("footnote", 4)}</w:p>`,
    ].join(""),
    { footnotes: ["Wheel book, leaf 2.", "Frost table, January.", "Honey sales.", "Barge list."] },
  );

const opened = async (...flags: string[]): Promise<string> => {
  const file = mill();
  await runAo(["open", file, ...flags], {});
  return file;
};
const without = (file: string, words: string): void =>
  editBody(file, (lines) => lines.map((l) => l.replace(words, "")));
const notes = (file: string): string => readFileSync(join(`${file}.ao`, "notes.md"), "utf8");

it("is saved with its note while Track Changes is on", async () => {
  const file = await opened("--track");
  without(file, "The race froze twice.[^2] ");
  const out = await runAo(["save", file], {});
  expect(out.exit, out.text).toBe(0);
  expect(bodyLines(file).map((l) => l.slice(9))).toEqual(
    expect.arrayContaining(["The miller kept bees.[^3]", "The stones came by barge.[^4]"]),
  );
  expect(notes(file)).toContain("[^3]: Honey sales.");
});

it.each([
  ["written directly", []],
  ["tracked", ["--track"]],
])("is named in the receipt by the number the agent read, %s", async (_, flags) => {
  const file = await opened(...flags);
  without(file, "The race froze twice.[^2] ");
  const out = await runAo(["save", file], {});
  expect(out.text).toContain("(deleted [^2])");
  expect(out.text).toContain('"The race froze twice.[^2] The miller" → "The miller"');
  expect(out.text).not.toMatch(/⟦fn|\[\^3\]/u);
});

const by = 'w:id="41" w:author="Odo Pelt" w:date="2026-03-02T08:00:00Z"';
it.each([
  ["a deletion accepted", "del", "accept"],
  ["an insertion rejected", "ins", "reject"],
] as const)("goes with another author's change that holds it, %s", async (_, kind, choice) => {
  const words = kind === "del" ? "delText" : "t";
  const file = mill(
    `<w:${kind} ${by}><w:r><w:${words} xml:space="preserve">The race froze twice.</w:${words}></w:r>${noteRef("footnote", 2)}</w:${kind}>`,
  );
  await runAo(["open", file], {});
  editBody(file, (lines) => lines.map((l) => l.replace("↳ pending ", `↳ ${choice} `)));
  const out = await runAo(["save", file], {});
  expect(out.exit, out.text).toBe(0);
  expect(bodyLines(file).map((l) => l.slice(9).trim())).toEqual(
    expect.arrayContaining(["The miller kept bees.[^2]", "The stones came by barge.[^3]"]),
  );
  expect(notes(file)).not.toContain("Frost table");
  expect(notes(file)).toContain("[^2]: Honey sales.");
});
