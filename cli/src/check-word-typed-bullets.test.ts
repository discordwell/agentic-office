// ao check on lines that begin with a typed bullet and are no list, whose second line starts under the bullet: named once,
// with the list of the file they could take. Lines that hang, that stay on one line, and those of an old file that had
// them so are not.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies } from "./testing/files.ts";
import { para } from "./testing/toc.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

async function findings(now: string, old?: string): Promise<string[]> {
  const { text } = await runAo(["check", now, ...(old === undefined ? [] : ["--against", old])], { PATH: "" });
  return text.split("\n").filter((l) => l.startsWith("- "));
}

const LONG = [
  "• The chain is laid first, from the deep end to the shallow one, and is left to settle on the ground for a day and a night before the buoy is tied to it.",
  "• The light is tried at dusk by the one who rowed out, and again an hour later from the beach, since a lamp that shows at ten yards may not show at a mile.",
];
const SHORT = ["• The buoy is red", "• The rope is new"];
const HEAD = para("How a buoy is laid.");
const buoys = (more: string): string => wordFile("Buoys.docx", HEAD + more);
const lines = (all: readonly string[], look = ""): string => all.map((l) => `<w:p><w:pPr>${look}</w:pPr><w:r><w:t>${l}</w:t></w:r></w:p>`).join("");

it("names lines with a typed bullet that wrap under it, with the list of the file they could be of", async () => {
  const seen =
    '4 lines begin with a typed bullet and are no list, so the second line of 2 starts under the bullet, not under the words: "• The chain is laid first, from the dee…" and "• The light is tried at dusk by the one…"';
  expect(await findings(buoys(lines([...LONG, ...SHORT])))).toEqual([expect.stringContaining(`- the text: ${seen}. Give the lines the style "List Bullet" and take the typed bullets out, or set a tab behind each bullet`)]);
  const listed = para("Rowers wear a vest", "ListBullet");
  expect(await findings(buoys(listed + lines([...LONG, ...SHORT])), buoys(listed))).toEqual([
    `- the text: ${seen}. Take the typed bullets out and give the lines the list look of "Rowers wear a vest" (its style and its w:numPr).`,
  ]);
});

it("says nothing of lines that hang, that stay on one line, of one alone, or where the old file typed its bullets", async () => {
  expect(await findings(buoys(lines(LONG.map((l) => l.replace("• ", "•</w:t><w:tab/><w:t>")), '<w:ind w:left="360" w:hanging="360"/>')))).toEqual([]);
  expect(await findings(buoys(lines(SHORT)))).toEqual([]);
  expect(await findings(buoys(lines(LONG.slice(0, 1))))).toEqual([]);
  expect(await findings(buoys(lines([...LONG, ...LONG.map((l) => l.replace("The", "Then the"))])), buoys(lines(LONG)))).toEqual([]);
});
