// A page that holds only the end of a section carried over from the page before, five drawn lines or fewer, before the
// next section's heading or the document's end: ao look names the section and the one-line moves that keep that end
// with the line before it or start the section on a new page. A stand-in soffice draws the pages.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, removeCopies } from "./testing/files.ts";
import { drawing, para } from "./testing/toc.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const VISITS = "Visiting the hives";
const HARVEST = "Harvest days";
const WINTER = "Winter care";
const V = [
  "Visitors sign the logbook at the gate before they walk to the hives.",
  "Veils and gloves wait on the hooks inside the shed door.",
  "Children stay behind the hedge unless a keeper walks with them.",
];
const H = [
  "Frames come off the hives only on dry afternoons in late summer.",
  "Each keeper weighs the full boxes before the spinning starts.",
  "The spinner is rinsed in warm water and left to dry overnight.",
  "Jars are labelled with the hive's colour and the week it was spun.",
  "Wax cappings go to the candle bench in the back room.",
  "Any honey left unclaimed after a month is sold at the harvest fair.",
];
const W = "Hives are wrapped in felt once the first frost has come.";

/** A handbook of two sections, a third after them with `winter`, opened, then drawn as `pages` and looked at. */
async function looked(
  pages: readonly (readonly string[])[],
  winter: boolean,
): Promise<{ readonly text: string; readonly at: (words: string) => string }> {
  const blocks = [
    para(VISITS, "Heading1"),
    ...V.map((t) => para(t)),
    para(HARVEST, "Heading1"),
    ...H.map((t) => para(t)),
    ...(winter ? [para(WINTER, "Heading1"), para(W)] : []),
  ];
  const file = wordFile("Hive handbook.docx", blocks.join(""));
  expect((await runAo(["open", file], {})).exit).toBe(0);
  const lines = bodyLines(file);
  const at = (words: string): string =>
    /^\{([0-9a-z]{6})\}/u.exec(lines.find((l) => l.includes(words)) ?? "")?.[1] ?? "?";
  const look = await runAo(["look", file], drawing(pages));
  expect(look.exit).toBe(0);
  return { text: look.text, at };
}

const FIRST = [VISITS, ...V, HARVEST];
const tailNote = (text: string): string[] =>
  text.split("\n").filter((l) => l.includes("holds only the end of the section"));

describe("a page that holds only the end of a section", () => {
  it("is named with its section and the moves, before the document's end or the next section's heading", async () => {
    for (const winter of [false, true]) {
      const pages = [[...FIRST, ...H.slice(0, 4)], H.slice(4), ...(winter ? [[WINTER, W]] : [])];
      const { text, at } = await looked(pages, winter);
      const said = tailNote(text);
      expect(said).toHaveLength(1);
      expect(said[0]).toMatch(
        new RegExp(
          `^page 2: .*\\{${at(HARVEST)}\\}.*${winter ? "next section's heading" : "document's end"}`,
          "u",
        ),
      );
      // Keep the end with the line before it, or start the section on a new page.
      expect(said[0]).toContain(`[keep with next] on the line before them, {${at(H[3] ?? "")}}`);
      expect(said[0]).toContain("[page break before] on its heading's line");
    }
  });

  it("is named at five drawn lines and not at six, nor where the page opens a section or holds the next heading", async () => {
    const five = await looked([[...FIRST, ...H.slice(0, 1)], H.slice(1)], false);
    expect(tailNote(five.text)).toHaveLength(1);
    // Six lines on page 2, and page 3 opens the next section.
    const six = await looked([FIRST, H, [WINTER, W]], true);
    expect(tailNote(six.text)).toEqual([]);
    const holds = await looked(
      [
        [...FIRST, ...H.slice(0, 4)],
        [...H.slice(4), WINTER, W],
      ],
      true,
    );
    expect(tailNote(holds.text)).toEqual([]);
  });
});
