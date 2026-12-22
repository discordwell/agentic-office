// A save that wrote nothing names each edited line that reads again as before it, with both readings, so that an edit
// it read as none is seen: it never answers such an edit with the bare words that no change was needed.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies } from "./testing/files.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const r = (t: string): string => `<w:r><w:t xml:space="preserve">${t}</w:t></w:r>`;
const FILE = `<w:p><w:pPr><w:spacing w:after="240"/></w:pPr>${r("The slipway is swept at noon.")}</w:p><w:p>${r("The rope is new.")}</w:p>`;

describe("a save whose edits ask for nothing the file does not have", () => {
  it("names the line that reads again as before, with what was written and what it reads", async () => {
    const file = wordFile("Slipway.docx", FILE);
    await runAo(["open", file], {});
    const at = bodyLines(file).findIndex((l) => l.includes("[12 pt after]")) + 1;
    expect(at).toBeGreaterThan(0);
    editBody(file, (ls) => ls.map((l) => l.replace("12 pt after", "0 pt before · 12 pt after")));
    const saved = await runAo(["save", file], {});
    expect(saved.exit, saved.text).toBe(0);
    expect(saved.text).not.toContain("no change was needed");
    expect(saved.text).toContain("where one was to change the document, it has not:");
    expect(saved.text).toContain(
      `- body.md line ${at}: you wrote "[0 pt before · 12…", and it reads "[12…".`,
    );
  });

  it("says that no change was needed where only spaces between words differ", async () => {
    const file = wordFile("Slipway.docx", FILE);
    await runAo(["open", file], {});
    editBody(file, (ls) => ls.flatMap((l) => [l, ""]));
    const saved = await runAo(["save", file], {});
    expect(saved.exit, saved.text).toBe(0);
    expect(saved.text).toContain("no change was needed");
  });
});
