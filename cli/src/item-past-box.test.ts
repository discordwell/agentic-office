// A text box a list item holds shows on a line of its own under the item's, and parts no list: a new item written under
// it, or between the two lines, is the list's next, as the file has nothing between them, where it started a list of
// its own and the receipt did not say so.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies } from "./testing/files.ts";
import { paragraphOf } from "./testing/lists.ts";
import { p, r } from "./testing/pond.ts";
import { boxRun } from "./testing/text-boxes.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const item = (...runs: string[]): string =>
  `<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="2"/></w:numPr></w:pPr>${runs.join("")}</w:p>`;
const box = (words: string, id: number): string => boxRun(p(r(words)), id);
const LIST = [item(r("Lift the latch.")), item(r("Oil the hinge."), box("Mind the step.", 21))];
/** A numbered list with a text box on its second item, its last or with one more under it. */
const body = (...more: string[]): string =>
  [p(r("Before the mill opens.")), ...LIST, ...more, p(r("The old wheel turns slowly."))].join("");
const STEP = "⟦text box: ";

async function saved(blocks: string, edit: (ls: string[]) => string[], ...flags: string[]) {
  const file = wordFile("Mill.docx", blocks);
  expect((await runAo(["open", file], {})).exit).toBe(0);
  editBody(file, edit);
  const out = await runAo(["save", file, ...flags], {});
  expect(out.exit, out.text).toBe(0);
  return { file, lines: bodyLines(file).map((l) => l.replace(/^\{[^}]*\} ?/u, "")) };
}
describe.each([["directly"], ["with changes tracked", "--track"]])("a save made %s", (_, ...flags) => {
  it.each([
    ["- Wipe the scales.", "over", 0],
    ["- Wipe the scales.", "under", 1],
    ["3. Wipe the scales.", "over", 0],
    ["3. Wipe the scales.", "under", 1],
  ] as const)("the new item '%s' %s the box's line is the list's next", async (typed, __, side) => {
    const { file, lines } = await saved(
      body(),
      (ls) => ls.toSpliced(ls.findIndex((l) => l.includes(STEP)) + side, 0, typed, "- Shut the gate."),
      ...flags,
    );
    expect(paragraphOf(file, "Wipe the scales.").numId).toBe("2");
    expect(lines).toContain("- ⟨3.⟩ Wipe the scales.");
    expect(lines).toContain("- ⟨4.⟩ Shut the gate.");
  });

  it("a number left out over a box is the list's to give, where an item under it keeps its own", async () => {
    const { file, lines } = await saved(
      body(item(r("Sweep the floor."))),
      (ls) =>
        ls.map((l) =>
          l.replace("⟨1.⟩ ", "").replace("⟨2.⟩ Oil the hinge.", "Oil the hinge well."),
        ),
      ...flags,
    );
    expect(lines).toContain("- ⟨1.⟩ Lift the latch.");
    expect(lines).toContain("- ⟨2.⟩ Oil the hinge well.");
    expect(paragraphOf(file, "Lift the latch.").numId).toBe("2");
  });
});
