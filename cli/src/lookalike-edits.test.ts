// A look-alike the agent types in a word it otherwise keeps, beside another edit of the same line: a dash for another
// dash, a curly quote, a no-break space or a one-character ellipsis typed for the plain form is an edit, written and
// listed; a plain quote, space or three dots typed where the file has its curly, no-break or one-character form stays
// as the file has it, and the receipt says so.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies } from "./testing/files.ts";
import { marks } from "./testing/pond.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const p = (s: string, style = ""): string =>
  `<w:p>${style === "" ? "" : `<w:pPr><w:pStyle w:val="${style}"/></w:pPr>`}<w:r><w:t xml:space="preserve">${s}</w:t></w:r></w:p>`;
const cell = (s: string): string => `<w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>${p(s)}</w:tc>`;
const table = (a: string, b: string): string =>
  `<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/><w:gridCol w:w="4000"/></w:tblGrid><w:tr>${cell(a)}${cell(b)}</w:tr></w:tbl>`;

/** A file of `blocks`, opened, each line through `edit`, and saved; the receipt. */
async function saved(blocks: string, edit: (l: string) => string, track = false): Promise<{ file: string; text: string }> {
  const file = wordFile("Moss.docx", `${blocks}${p("The end.")}`);
  expect((await runAo(["open", file], {})).exit).toBe(0);
  editBody(file, (ls) => ls.map(edit));
  const s = await runAo(["save", file, ...(track ? ["--track"] : [])], {});
  expect(s.exit, s.text).toBe(0);
  return { file, text: s.text };
}

/** The body's lines of words as the folder now lays the file out, anchors off. */
const words = (file: string): string[] =>
  bodyLines(file).flatMap((l) => (/^\{\w+\} /u.test(l) ? [l.replace(/^\{\w+\} /u, "")] : []));

describe("a dash changed beside another edit of its line", () => {
  it.each([false, true])("is written and listed (tracked: %s)", async (track) => {
    const { file, text } = await saved(
      p("We planned for the next ten years and a scheme for 2030-2035 that puts moss first."),
      (l) => l.replace("next ten years", "next 10 years").replace("2030-2035", "2030–2035"),
      track,
    );
    expect(text).toContain('"next ten years" → "next 10 years", "2030-2035" → "2030–2035"');
    if (track) expect(marks(mainXml(file))).toEqual(expect.arrayContaining([expect.stringMatching(/^ins Agent .* "2030–2035"$/u)]));
    else expect(words(file)[0]).toBe("We planned for the next 10 years and a scheme for 2030–2035 that puts moss first.");
  });

  it.each([
    ["an en dash for a hyphen", "2026–2031", "2026-2031"],
    ["a no-break hyphen for a hyphen", "2026-2031", "2026‑2031"],
    ["a minus for a hyphen", "2026-2031", "2026−2031"],
    ["an em dash for an en dash", "2026–2031", "2026—2031"],
  ])("is written: %s, in a heading and a table cell too", async (_, was, now) => {
    const blocks = [p(`Runs ${was} in ten parts`, "Heading1"), table("years", `${was} in ten parts`), p(`It runs ${was} in ten parts.`)];
    const { file } = await saved(blocks.join(""), (l) => l.replaceAll(`${was} in ten`, `${now} in 10`));
    const shown = words(file);
    expect(shown[0]).toBe(`# Runs ${now} in 10 parts`);
    expect(shown).toContain(`| years | ${now} in 10 parts |`);
    expect(shown).toContain(`It runs ${now} in 10 parts.`);
  });
});

describe("a quote, space or ellipsis typed beside another edit of its line", () => {
  it("is written where the agent types the curly, no-break or one-character form", async () => {
    const { file, text } = await saved(
      [p("It's the ten o'clock boat."), p("Pay 6 kg for ten sacks."), p("Wait... for ten minutes.")].join(""),
      (l) => l.replace("It's the ten o'clock", "It’s the 10 o’clock").replace("6 kg for ten", "6⍽kg for 10").replace("Wait... for ten", "Wait… for 10"),
    );
    expect(words(file).slice(0, 3)).toEqual(["It’s the 10 o’clock boat.", "Pay 6⍽kg for 10 sacks.", "Wait… for 10 minutes."]);
    expect(text).toContain('"6 kg" → "6⍽kg"');
  });

  it("stays as the file has it where the agent types the plain form, and the receipt says so", async () => {
    const { file, text } = await saved(
      [p("It’s the ten o’clock boat."), p("Pay 5\u00a0kg for ten bags."), p("Hold… for ten hours.")].join(""),
      (l) => l.replace("It’s the ten o’clock", "It's the 10 o'clock").replace("5⍽kg for ten", "5 kg for 10").replace("Hold… for ten", "Hold... for 10"),
    );
    expect(words(file).slice(0, 3)).toEqual(["It’s the 10 o’clock boat.", "Pay 5⍽kg for 10 bags.", "Hold… for 10 hours."]);
    expect(text).toContain(
      "- note: body.md lines 1-3: 4 plain characters typed for the file's own apostrophe, ellipsis, space kept as the file has them: to change one, write the character itself, as ’ or ⍽",
    );
  });
});
