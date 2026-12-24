// A sentence taken out of a paragraph as a whole takes its footnote and its comment with it: ao check names neither as
// gone. A note that goes while its sentence stays, or where the sentence was written anew, is named.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies } from "./testing/files.ts";
import { withComments, wordFile, wordFileWithNotes } from "./testing/word.ts";

afterEach(removeCopies);

const run = (t: string): string => `<w:r><w:t xml:space="preserve">${t}</w:t></w:r>`;
const note = (id: number): string => `<w:r><w:footnoteReference w:id="${id}"/></w:r>`;
const [MILL, PHOTO, HOUSE] = ["The mill stands at the foot of the weir.", "A photograph of 1911 shows its wheel.", "The house is let to a potter."];
const NOTES = ["Survey of 1880, sheet 4.", "Tannery Museum, no. 212."];
const file = (runs: string, notes: readonly string[]): string => wordFileWithNotes("The mill.docx", `<w:p>${runs}</w:p><w:p>${run("It was last used in the winter of 1938.")}</w:p>`, notes);
const OLD = (): string => file(run(MILL) + note(1) + run(` ${PHOTO}`) + note(2) + run(` ${HOUSE}`), NOTES);

async function gone(now: string, old: string): Promise<string[]> {
  const { text } = await runAo(["check", now, "--against", old], { PATH: "" });
  return text.split("\n").filter((l) => l.includes("gone"));
}

it("says nothing of a footnote whose sentence was taken out as a whole", async () => {
  expect(await gone(file(run(MILL) + note(1) + run(` ${HOUSE}`), [NOTES[0] ?? ""]), OLD())).toEqual([]);
  expect(await gone(file(run(PHOTO) + note(1) + run(` ${HOUSE}`), [NOTES[1] ?? ""]), OLD())).toEqual([]);
});

it("names one whose sentence stays, stands in other words, or lost its neighbour alone", async () => {
  const said = [expect.stringContaining('the footnote "Tannery Museum, no. 212." in "')];
  const first = [NOTES[0] ?? ""];
  expect(await gone(file(run(MILL) + note(1) + run(` ${PHOTO} ${HOUSE}`), first), OLD())).toEqual(said);
  expect(await gone(file(run(MILL) + note(1) + run(` Its wheel can be seen on a photograph of 1911. ${HOUSE}`), first), OLD())).toEqual(said);
  expect(await gone(file(run(MILL) + note(1) + run(` ${PHOTO}`), first), OLD())).toEqual(said);
});

it("says nothing of a comment on such a sentence, and names one on a sentence that stays", async () => {
  const on = (t: string): string => `<w:commentRangeStart w:id="0"/>${run(t)}<w:commentRangeEnd w:id="0"/><w:r><w:commentReference w:id="0"/></w:r>`;
  const old = wordFile("The mill.docx", `<w:p>${run(`${MILL} `)}${on(PHOTO)}${run(` ${HOUSE}`)}</w:p>`);
  withComments(old, `<w:comment w:id="0" w:author="Ottar Brisk"><w:p>${run("Which museum holds it?")}</w:p></w:comment>`);
  expect(await gone(wordFile("The mill.docx", `<w:p>${run(`${MILL} ${HOUSE}`)}</w:p>`), old)).toEqual([]);
  expect(await gone(wordFile("The mill.docx", `<w:p>${run(`${MILL} ${PHOTO}`)}</w:p>`), old)).toEqual([expect.stringContaining("Which museum holds it?")]);
});
