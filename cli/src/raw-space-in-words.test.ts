// Words that hold a tab or a line's end as a plain character, as some programs write them. A line of them is changed as
// any other, tracked or not.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies } from "./testing/files.ts";
import { del, ins, p, r, WENNA } from "./testing/pond.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

/** The words that stand in the file, a tab and any space as one space. */
const words = (file: string): string =>
  mainXml(file)
    .replace(/<w:del\b.*?<\/w:del>/gsu, "")
    .replace(/<w:tab\/>/gu, " ")
    .replace(/<[^>]*>/gu, "")
    .replace(/\s+/gu, " ");

describe.each([
  ["a line's end", "\n"],
  ["a line's end and the indent after it", "\n      "],
  ["a tab", "\t"],
])("%s in a line's words", (_, space) => {
  it.each([[[]], [["--track"]]])("lets the line be reworded and a change in it be accepted %j", async (mode) => {
    const file = wordFile(
      "Berths.docx",
      `${p(r(`Term:${space}12 months `), del(5, WENNA, "flat "), ins(6, WENNA, "firm "), r("and fixed."))}${p(r(`Fee:${space}9 pounds a week.`))}`,
    );
    expect((await runAo(["open", file, ...mode], {})).exit).toBe(0);
    editBody(file, (ls) => ls.map((l) => l.replace("↳ pending ", "↳ accept ").replace("a week", "a month")));
    const out = await runAo(["save", file], {});
    expect(out.exit, out.text).toBe(0);
    expect(words(file)).toContain("Term: 12 months firm and fixed.Fee: 9 pounds a month.");
    expect(bodyLines(file).some((l) => l.includes("Wenna"))).toBe(false);
  });
});
