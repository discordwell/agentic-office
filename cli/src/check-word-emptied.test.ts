// ao check on tracked changes that take or put a paragraph's words, or a row's, and not the paragraph or the row: once
// the change is accepted, or turned down, an empty one stays.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies } from "./testing/files.ts";
import { run } from "./testing/toc.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

async function findings(now: string, old: string): Promise<string[]> {
  const { text } = await runAo(["check", now, "--against", old], { PATH: "" });
  return text.split("\n").filter((l) => l.startsWith("- "));
}

const BY = 'w:id="90" w:author="Odalys Marrack" w:date="2031-05-04T09:00:00Z"';
const struck = (words: string): string => `<w:del ${BY}><w:r><w:delText xml:space="preserve">${words}</w:delText></w:r></w:del>`;
const put = (words: string): string => `<w:ins ${BY}>${run(words)}</w:ins>`;
/** A paragraph of these runs, its end struck or put in too where `mark` says so, and an item of the numbered list. */
const line = (runs: string, mark: "" | "del" | "ins" = "", isItem = false): string =>
  `<w:p><w:pPr>${isItem ? '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="2"/></w:numPr>' : ""}${mark === "" ? "" : `<w:rPr><w:${mark} ${BY}/></w:rPr>`}</w:pPr>${runs}</w:p>`;
const item = (runs: string, mark: "" | "del" | "ins" = ""): string => line(runs, mark, true);
const letter = (...blocks: readonly string[]): string => wordFile("Slip rules.docx", blocks.join(""));

const [FIRST, KEY, WASH, LAST] = ["Sign the book before you go out.", "Leave the key with the warden.", "Wash the boat when you are back.", "The members may change these rules in May."];
const rules = (): string => letter(item(run(FIRST)), item(run(KEY)), item(run(WASH)), line(run(LAST)));

it("names an item whose words are struck out and whose paragraph is not, and none that goes with its words", async () => {
  expect(await findings(letter(item(run(FIRST)), item(struck(KEY)), item(run(WASH)), line(run(LAST))), rules())).toEqual([
    `- the paragraph "${KEY}": its words are struck out as a tracked change and its paragraph's end is not, so an empty item of the list stays once the change is accepted. Strike the end too: <w:rPr><w:del w:id="…" w:author="…" w:date="…"/></w:rPr> at the end of its w:pPr.`,
  ]);
  expect(await findings(letter(item(struck(FIRST)), item(struck(KEY)), item(run(WASH)), line(run(LAST))), rules())).toEqual([
    expect.stringContaining(`the paragraph "${FIRST}" and 1 more: their words are struck out as a tracked change and their paragraphs' ends are not, so 2 empty items of the list stay once the change is accepted. Strike each end too:`),
  ]);
  for (const now of [
    // Struck with its end; with other words in its place; the last of the file.
    letter(item(run(FIRST)), item(struck(KEY), "del"), item(run(WASH)), line(run(LAST))),
    letter(item(run(FIRST)), item(struck(KEY) + put("Hang the key up.")), item(run(WASH)), line(run(LAST))),
    letter(item(run(FIRST)), item(run(KEY)), item(run(WASH)), line(struck(LAST))),
  ]) {
    expect(await findings(now, rules())).toEqual([]);
  }
  // One that was so before.
  const had = letter(item(run(FIRST)), item(struck(KEY)), item(run(WASH)), line(run(LAST)));
  expect(await findings(letter(item(run(FIRST)), item(struck(KEY)), item(run(WASH)), line(run(LAST) + put(" Ask the warden."))), had)).toEqual([]);
});

it("says nothing of an item struck from the end of the one before on, as Word does it, nor that the one before is no item now", async () => {
  expect(await findings(letter(item(run(FIRST), "del"), item(struck(KEY)), item(run(WASH)), line(run(LAST))), rules())).toEqual([]);
});

it("names a new paragraph whose words are put in as a tracked change and whose end is not, but no empty line filled in", async () => {
  const doors = "Close the doors of the shed at night.";
  const having = (...more: readonly string[]): string => letter(item(run(FIRST)), item(run(KEY)), ...more, item(run(WASH)), line(run(LAST)));
  expect(await findings(having(item(put(doors))), rules())).toEqual([
    `- the paragraph "${doors}": its words are put in as a tracked change and its paragraph's end is not, so an empty item of the list stays if the change is turned down. Mark the end as put in too: <w:rPr><w:ins w:id="…" w:author="…" w:date="…"/></w:rPr> at the end of its w:pPr.`,
  ]);
  expect(await findings(having(item(put(doors), "ins")), rules())).toEqual([]);
  // As Word does it where somebody types on from the end of the line before.
  expect(await findings(letter(item(run(FIRST)), item(run(KEY), "ins"), item(put(doors)), item(run(WASH)), line(run(LAST))), rules())).toEqual([]);
  expect(await findings(having(line(put(doors))), having(line("")))).toEqual([]);
});

it("names a table's row whose words are struck out in each cell and that is not struck itself", async () => {
  const table = (...rows: readonly (readonly [mark: string, ...cells: readonly string[]])[]): string =>
    `<w:tbl><w:tblPr><w:tblW w:w="6000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>${rows
      .map(([mark, ...cells]) => `<w:tr>${mark}${cells.map((c) => `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr>${line(c)}</w:tc>`).join("")}</w:tr>`)
      .join("")}</w:tbl>`;
  const boats = (mark: string, day: string, boat: string): string =>
    letter(line(run(LAST)), table(["", run("Day"), run("Boat")], [mark, day, boat], ["", run("Sunday"), run("The skiff")]), line(run(WASH)));
  const old = boats("", run("Friday"), run("The punt"));
  expect(await findings(boats("", struck("Friday"), struck("The punt")), old)).toEqual([
    '- the row "Friday | The punt": its words are struck out as a tracked change and the row itself is not, so an empty row stays once the change is accepted. Strike the row too: <w:del w:id="…" w:author="…" w:date="…"/> at the end of its w:trPr.',
  ]);
  expect(await findings(boats(`<w:trPr><w:del ${BY}/></w:trPr>`, struck("Friday"), struck("The punt")), old)).toEqual([]);
  expect(await findings(boats("", run("Friday"), struck("The punt")), old)).toEqual([]);
});
