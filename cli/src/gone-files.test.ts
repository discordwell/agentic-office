// A folder file the save's new layout lacks is named as gone, not among the files "laid out anew", so the next command
// does not read it.
import { existsSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, removeCopies } from "./testing/files.ts";
import { wordFileWithNotes } from "./testing/word.ts";

afterEach(removeCopies);

const para = (t: string): string => `<w:p><w:r><w:t>${t}</w:t></w:r></w:p>`;
const noted = (t: string): string =>
  `<w:p><w:r><w:t>${t}</w:t></w:r><w:r><w:footnoteReference w:id="1"/></w:r></w:p>`;

describe("a folder file the save's new layout lacks", () => {
  it("is named as no longer in the folder, not as laid out anew", async () => {
    const file = wordFileWithNotes("Notes.docx", `${para("Alpha.")}${noted("Beta.")}`, ["A note."]);
    await runAo(["open", file], {});
    expect(existsSync(join(`${file}.ao`, "notes.md"))).toBe(true);
    editBody(file, (lines) => lines.filter((l) => !l.includes("Beta.")));
    const saved = await runAo(["save", file], {});
    expect(saved.exit).toBe(0);
    expect(existsSync(join(`${file}.ao`, "notes.md"))).toBe(false);
    const laidOut = saved.text.split("\n").find((l) => l.startsWith("Read again before editing"));
    expect(laidOut ?? "").not.toContain("notes.md");
    expect(saved.text).toContain("No longer in the folder: notes.md.");
  });
});
