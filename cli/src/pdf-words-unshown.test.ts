// Words a script put on a PDF's page with a cut down font whose own list numbers its letters otherwise than the page
// does: the page's drawing shows them, and readers that go by the list leave them blank or draw other letters. ao look
// and ao check name them with the way that puts them right, which ends with a page every reader draws alike.
import { writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { cutFontPdf } from "./testing/cut-font-pdf.ts";
import { partOf } from "./testing/embedded-part.ts";
import { removeCopies, written } from "./testing/files.ts";
import { madeFont } from "./testing/made-font.ts";
import { linesMade, printedText } from "./testing/printed-words.ts";

afterEach(removeCopies);

const WORDS = ["目录", "第一章"];
const APART = cutFontPdf(WORDS, 40);
const ALIKE = cutFontPdf(WORDS, 1);
const NAMED = /Page 1: "目录" and "第一章" are drawn here, but are blank or other letters in some readers.*StallSong/u;

describe("words in a font whose list numbers its letters otherwise than the page does", () => {
  it("are named by a look, though the page's drawing shows them, and by an open", async () => {
    const file = written("Tandem yard.pdf", APART);
    expect(await printedText(file)).toBe("Tandem yard 目录 第一章");
    const looked = (await runAo(["look", file], {})).text;
    expect(looked).toMatch(NAMED);
    expect(looked).not.toContain("pages/01.md");
    expect((await runAo(["open", file], {})).text).toMatch(new RegExp(`${NAMED.source}.*pages/01\\.md`, "u"));
  });

  it("are no matter where the list and the page say one number", async () => {
    const file = written("Tandem yard.pdf", ALIKE);
    expect((await runAo(["look", file], {})).text).not.toMatch(/some readers|every reader/u);
    expect((await runAo(["check", file], {})).exit).toBe(0);
  });

  it("are no matter where each letter's program is one call of the subroutine that draws it", async () => {
    const file = written("Tandem yard.pdf", cutFontPdf(WORDS, 1, true));
    expect((await runAo(["look", file], {})).text).not.toMatch(/some readers|every reader/u);
    expect((await runAo(["check", file], {})).text).toContain("nothing to mend found");
  });

  it("are named by a check of the file against the file as it was, and not where they stood there", async () => {
    const [now, was] = [written("Tandem yard.pdf", APART), written("Tandem yard before.pdf", cutFontPdf([], 1))];
    const said = await runAo(["check", now, "--against", was], {});
    expect(said.exit).toBe(1);
    expect(said.text).toMatch(/- page 1: "目录" and "第一章" are drawn here, but are blank/u);
    expect((await runAo(["check", now, "--against", written("Tandem yard then.pdf", APART)], {})).exit).toBe(0);
  });

  it("are drawn by every reader once taken out and written again, in no font of that kind", async () => {
    const file = written("Tandem yard.pdf", APART);
    writeFileSync(join(dirname(file), "Yard Gothic.otf"), madeFont({ family: "Yard Gothic", letters: WORDS.join(""), outlines: "cff" }));
    const out = await linesMade(file, (l) => l.filter((x) => !WORDS.some((w) => x.includes(w))));
    expect([out.exit, await printedText(file)]).toEqual([0, "Tandem yard"]);
    const save = await linesMade(file, (l) => [...l, ...WORDS.map((w) => `{"Yard Gothic"} ${w}`)]);
    expect([save.exit, await printedText(file)]).toEqual([0, "Tandem yard 目录 第一章"]);
    expect((await partOf(file, "YardGothic")).text).toBe("目录第一章");
    expect((await runAo(["look", file], {})).text).not.toContain("some readers");
  });

  it("lend their font to no new line beside them", async () => {
    const file = written("Tandem yard.pdf", APART);
    const save = await linesMade(file, (l) => [...l, "第一目录"]);
    expect(save.text).toMatch(/"第一目录" is printed .* in (?!StallSong)|no font of the file or of this machine holds/u);
    expect(save.text).not.toMatch(/第一目录.* in StallSong/u);
  });
});
