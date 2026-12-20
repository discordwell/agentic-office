// After a Word save that wrote and a second save refused whole, the refusal names the command that drops only its
// edits (ao open --fresh), and ao undo, while the folder holds those edits, says what it would take back and leaves
// the file and the folder as they are; once the folder holds none, it takes back the save before.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies } from "./testing/files.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

/** The file's words, run by run joined. */
const words = (file: string): string =>
  [...mainXml(file).matchAll(/<w:t(?: [^>]*)?>([^<]*)</gu)].map((t) => t[1]).join("");

const para = (t: string): string => `<w:p><w:r><w:t xml:space="preserve">${t}</w:t></w:r></w:p>`;

/** A file saved once with "nine" for "ten", then a save refused whole: a lone ⟦ is no object a line can hold. */
async function refusedAfterSaved(): Promise<string> {
  const file = wordFile(
    "Ferry times.docx",
    para("The ferry leaves at ten.") + para("Tickets are sold on board."),
  );
  expect((await runAo(["open", file], {})).exit).toBe(0);
  editBody(file, (ls) => ls.map((l) => l.replace("at ten", "at nine")));
  expect((await runAo(["save", file], {})).exit).toBe(0);
  editBody(file, (ls) => ls.map((l) => l.replace("sold on board", "sold ⟦on board")));
  const refused = await runAo(["save", file], {});
  expect(refused.text).toMatch(/^Not saved: /u);
  return file;
}

describe("ao undo after a refused save", () => {
  it("is named by the refusal beside ao open --fresh, which drops only the refused edits", async () => {
    const file = wordFile("Ferry times.docx", para("The ferry leaves at ten."));
    expect((await runAo(["open", file], {})).exit).toBe(0);
    editBody(file, (ls) => ls.map((l) => l.replace("at ten", "at ⟦ten")));
    const refused = await runAo(["save", file], {});
    expect(refused.text).toMatch(/^Not saved: /u);
    expect(refused.text).toContain('ao open "Ferry times.docx" --fresh');
  });

  it("says what it would take back and changes nothing while the folder holds edits no save took", async () => {
    const file = await refusedAfterSaved();
    const held = await runAo(["undo", file], {});
    expect(held.exit).toBe(1);
    expect(held.text).toMatch(/^Not undone: /u);
    expect(held.text).toContain('ao open "Ferry times.docx" --fresh');
    expect(words(file)).toContain("at nine");
    expect(bodyLines(file).some((l) => l.includes("sold ⟦on board"))).toBe(true);
    expect((await runAo(["open", file, "--fresh"], {})).exit).toBe(0);
    expect(words(file)).toContain("at nine");
    expect((await runAo(["undo", file], {})).text).toMatch(/^Undone: /u);
    expect(words(file)).toContain("at ten");
  });
});
