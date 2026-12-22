// The body's last line, [A4 portrait · margins 72 pt] ⟦end of the document⟧, in a save. Words it cannot read leave the
// line as the agent wrote it, as every refused line is left, where the save wrote the old page setup over it; a value
// no page has is refused with that line's own words to go back to; and the margin of one side reads in a word of its
// own, "top 10 pt" or "top and bottom 10 pt", beside the word for every side.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies } from "./testing/files.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const END = "⟦end of the document⟧";
const WAS = `[A4 portrait · margins 72 pt] ${END}`;
const BODY = ["The kit.", "Last line."]
  .map((t) => `<w:p><w:r><w:t>${t}</w:t></w:r></w:p>`)
  .join("");

/** Saves the file with this [ ] on its last line, and another line's words changed. */
async function paged(setup: string, ...flags: string[]) {
  const file = wordFile("Guide.docx", BODY);
  await runAo(["open", file], {});
  expect(bodyLines(file)).toContain(WAS);
  editBody(file, (ls) =>
    ls.map((l) => (l === WAS ? `[${setup}] ${END}` : l.replace("The kit", "The new kit"))),
  );
  const saved = await runAo(["save", file, ...flags], {});
  return { file, exit: saved.exit, text: saved.text };
}

/** The page's margins in points as the save leaves them: top, right, bottom, left. */
function margins(file: string): number[] {
  const now = mainXml(file).replace(/<w:sectPrChange[\s\S]*?<\/w:sectPrChange>/gu, "");
  const mar = /<w:pgMar [^>]*>/u.exec(now)?.[0] ?? "";
  return ["top", "right", "bottom", "left"].map(
    (s) => Number(new RegExp(`w:${s}="(\\d+)"`, "u").exec(mar)?.[1]) / 20,
  );
}

describe("the last line of a save that refuses it", () => {
  for (const flags of [[], ["--track"]])
    it(`stays as the agent wrote it, and the rest is saved${flags.length > 0 ? ", tracked" : ""}`, async () => {
      const setup = "A4 portrait · margins 30 pt · tight all round";
      const { file, exit, text } = await paged(setup, ...flags);
      expect(exit, text).toBe(1);
      expect(text).toContain("[tight all round] is not a page setup a save can write");
      expect(text).toContain(`write instead: ${WAS}`);
      expect(mainXml(file)).toContain("new");
      expect(bodyLines(file).filter((l) => l.includes(END))).toEqual([`[${setup}] ${END}`]);
      // Put right, it is saved: nothing else of the line is typed again.
      editBody(file, (ls) => ls.map((l) => l.replace(" · tight all round", "")));
      expect((await runAo(["save", file], {})).exit).toBe(0);
      expect(margins(file)).toEqual([30, 30, 30, 30]);
    });

  it("is offered its own old words where the page can hold no such value", async () => {
    const { file, exit, text } = await paged("A4 portrait · margins 2000 pt");
    expect(exit).toBe(1);
    expect(text).toContain(`write instead: ${WAS}`);
    expect(bodyLines(file)).toContain(`[A4 portrait · margins 2000 pt] ${END}`);
  });
});

describe("the margin of one side", () => {
  it.each([
    ["margins 30 pt · top and bottom 10 pt", [10, 30, 10, 30]],
    ["margins 72 pt · top 10 pt · bottom 20 pt", [10, 72, 20, 72]],
    ["top margin 10 pt · margins 30 pt", [10, 30, 30, 30]],
    ["margins 72 pt · 1 cm left and right", [72, 28.35, 72, 28.35]],
    ["margins top 10 pt, left 30 pt", [10, 72, 72, 30]],
  ] as const)("reads in its own words: %s", async (words, points) => {
    const { file, exit, text } = await paged(`A4 portrait · ${words}`);
    expect(exit, text).toBe(0);
    margins(file).forEach((v, k) => expect(v).toBeCloseTo(points[k] ?? 0, 0));
  });
});
