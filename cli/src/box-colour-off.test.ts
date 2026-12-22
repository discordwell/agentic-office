// The colour taken off a boxed or ruled paragraph's word, [boxed in 1F3864] written [boxed], gives its lines the text's
// own colour, as that word does on a new line, where the save wrote nothing and put the colour back.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies } from "./testing/files.ts";
import { p, r } from "./testing/pond.ts";
import { decided } from "./testing/word-links.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const line = (side: string): string =>
  `<w:${side} w:val="single" w:sz="8" w:space="4" w:color="1F3864"/>`;
const BOX = ["top", "left", "bottom", "right"].map(line).join("");

describe.each([
  ["boxed", BOX],
  ["top rule", line("top")],
  ["left bar", line("left")],
])("[%s in 1F3864]", (word, borders) => {
  it.each([[[]], [["--track"]]])("loses its colour alone (%j)", async (flags) => {
    const file = wordFile(
      "Mill.docx",
      p(r("Mill rules.")) +
        `<w:p><w:pPr><w:pBdr>${borders}</w:pBdr></w:pPr>${r("Keep the gate shut.")}</w:p>` +
        p(r("Closed on Monday.")),
    );
    expect((await runAo(["open", file], {})).exit).toBe(0);
    expect(bodyLines(file)[1]).toContain(`[${word} in 1F3864] Keep`);
    editBody(file, (ls) => ls.map((l) => l.replace(" in 1F3864]", "]")));
    const s = await runAo(["save", file, ...flags], {});
    expect(s.exit, s.text).toBe(0);
    expect(bodyLines(file)[1]).toContain(`[${word}] Keep`);
    const now = decided(file, "accept");
    expect(now).not.toContain("1F3864");
    expect(now.match(/w:val="single"/gu)).toHaveLength(borders.split("<w:").length - 1);
    if (flags.length > 0) expect(decided(file, "reject")).toContain(borders);
    else expect(mainXml(file)).toBe(now);
  });
});
