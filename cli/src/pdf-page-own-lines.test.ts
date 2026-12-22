// The lines of a page's file that ao writes about the page, its first among them, print nothing: left out, moved or
// reworded, they are put back without a word, and hold back no line that does print.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { drawnPdf, words } from "./testing/drawn-pdf.ts";
import { removeCopies, written } from "./testing/files.ts";
import { linesMade, printedText, printedWords } from "./testing/printed-words.ts";

afterEach(removeCopies);

/** A file whose second page prints nothing. */
const yard = (): string => written("Tandem yard.pdf", drawnPdf([[words(72, 100, "The yard is open.")], []]));
const HEAD = "# Page 2 of 2 of Tandem yard.pdf";
const LETTER = ["# A letter from the chair", "Dear members,"];

describe("ao's own first line of a page's file", () => {
  it.each([
    ["left out", LETTER],
    ["under the words", [...LETTER, HEAD, "(no text)"]],
    ["cut short", ["# Page 2 of 2", ...LETTER]],
    ["with more in it", [`${HEAD}, printed "2"`, ...LETTER]],
    ["there, and the line under it gone", [HEAD, ...LETTER]],
  ])("%s, is put back, and the words are printed", async (_, lines) => {
    const file = yard();
    const save = await linesMade(file, () => lines, "02");
    expect(save.exit, save.text).toBe(0);
    expect(save.text).not.toMatch(/own line|Not written/u);
    expect(await printedText(file, 2)).toBe("A letter from the chair Dear members,");
    expect(readFileSync(join(`${file}.ao`, "pages", "02.md"), "utf8")).toMatch(/^# Page 2 of 2 of Tandem yard\.pdf\n/u);
  });

  it("changed alone, asks nothing of a save and does not hold a close", async () => {
    const file = yard();
    await runAo(["open", file], {});
    const page = join(`${file}.ao`, "pages", "02.md");
    const laid = readFileSync(page, "utf8");
    writeFileSync(page, laid.replace("Page 2 of 2", "Page 2 of 3"));
    const save = await runAo(["save", file], {});
    expect({ exit: save.exit, text: save.text }).toEqual({ exit: 0, text: expect.stringMatching(/^Nothing to save/u) });
    expect(readFileSync(page, "utf8")).toBe(laid);
    writeFileSync(page, "");
    expect((await runAo(["close", file], {})).exit).toBe(0);
  });

  it("is told from words that begin as it does", async () => {
    const file = yard();
    await linesMade(file, (l) => [...l, "# Page 3 of 7 of the ledger", "Page 4 of 7 of it is gone."], "02");
    expect(await printedText(file, 2)).toBe("Page 3 of 7 of the ledger Page 4 of 7 of it is gone.");
  });
});

describe("a heading typed as a Word file's folder has it", () => {
  it.each([
    ["[Heading 1] In this report", "# In this report"],
    ["[Title] In this report", "# In this report"],
    ["[Heading 2] In this report", "## In this report"],
    ["{centred} [Heading 1] In this report", "{centred} # In this report"],
    ["# {centred} In this report", "{centred} # In this report"],
  ])("%s is %s", async (typed, plain) => {
    const [a, b] = [yard(), yard()];
    await linesMade(a, (l) => [...l, typed], "02");
    await linesMade(b, (l) => [...l, plain], "02");
    expect(await printedText(a, 2)).toBe("In this report");
    expect(await printedWords(a, 2)).toEqual(await printedWords(b, 2));
  });

  it("before words the page prints already is refused with the way", async () => {
    const file = yard();
    const save = await linesMade(file, (l) => l.map((x) => x.replace("The yard is open.", "[Heading 1] The yard is open.")));
    expect(save.exit).toBe(1);
    expect(save.text).toContain("take the line out, save, and write it there again as `# words`");
    expect(await printedText(file)).toBe("The yard is open.");
  });
});
