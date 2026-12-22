// A Word save that writes some lines and not another offers ao undo in its receipt. The undo then puts the file back as
// it was before that save, and the folder keeps the line the save did not write as it was typed, for a save again once
// it is fixed; the lines it wrote read as before it. Edits typed after that save are no part of it: the undo says what
// it would take back and leaves them.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies } from "./testing/files.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

/** The file's words, run by run joined. */
const words = (file: string): string =>
  [...mainXml(file).matchAll(/<w:t(?: [^>]*)?>([^<]*)</gu)].map((t) => t[1]).join("");
const para = (t: string): string => `<w:p><w:r><w:t xml:space="preserve">${t}</w:t></w:r></w:p>`;
const TEXT = ["The oven was lit at six.", "It held its heat all night.", "Every loaf came out whole."];
const LONE = "It held its ⟦heat all night.";

/** A save that writes "at seven" for "at six" and not the second line, whose lone ⟦ no line can hold; its receipt. */
async function partSaved(...open: string[]): Promise<{ file: string; receipt: string }> {
  const file = wordFile("Quern.docx", TEXT.map(para).join(""));
  expect((await runAo(["open", file, ...open], {})).exit).toBe(0);
  editBody(file, (ls) => ls.map((l) => l.replace("at six", "at seven").replace("its heat", "its ⟦heat")));
  const { text } = await runAo(["save", file], {});
  expect(text).toMatch(/^Saved Quern\.docx: 1 change/u);
  expect(text).toContain('ao undo "Quern.docx" puts the file back as it was before this save.');
  return { file, receipt: text };
}

for (const open of [[], ["--track"]])
  it(`takes back a save that left a line unwritten, and keeps that line as typed${open.length > 0 ? ", tracked" : ""}`, async () => {
    const { file } = await partSaved(...open);
    const undo = await runAo(["undo", file], {});
    expect(undo.text).toMatch(
      /^Undone: Quern\.docx is back as it was before the last save, .* with the lines that save did not write as you typed them, in body\.md\.$/mu,
    );
    expect(undo.exit).toBe(0);
    expect(words(file)).toBe(TEXT.join(""));
    const lines = bodyLines(file).map((l) => l.replace(/^\{\w+\} /u, ""));
    expect(lines.slice(0, 3)).toEqual([TEXT[0], LONE, TEXT[2]]);

    editBody(file, (ls) => ls.map((l) => l.replace("its ⟦heat", "its warmth")));
    expect((await runAo(["save", file], {})).text).toMatch(/^Saved Quern\.docx: 1 change/u);
    expect(bodyLines(file)[0]).toContain("at six");
    expect(bodyLines(file)[1]).toContain("warmth");
  });

it("leaves edits typed after such a save, and says what it would take back", async () => {
  const { file } = await partSaved();
  editBody(file, (ls) => ls.map((l) => l.replace("Every loaf", "Each loaf")));
  const undo = await runAo(["undo", file], {});
  expect(undo.exit).toBe(1);
  expect(undo.text).toMatch(/^Not undone: the folder holds edits no save took, in body\.md\./u);
  expect(words(file)).toContain("at seven");
  expect(bodyLines(file)[2]).toContain("Each loaf");
});
