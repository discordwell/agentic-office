// A style's first use in a document tells its look once, and what a line was before only of a line the file held: a
// line the same save wrote was nothing before it.
import { rmSync } from "node:fs";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, inserted, removeCopies, written } from "./testing/files.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const plain = (text: string): string => `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>`;
const firstUses = (text: string): string[] =>
  text.split("\n").filter((l) => l.includes("is new to this document"));

describe("a style's first use in a receipt", () => {
  it("gives lines the same save wrote no look of before", async () => {
    const file = written("Spars.docx", new Uint8Array());
    rmSync(file);
    await runAo(["new", file], {});
    editBody(file, (ls) => [
      "[Title] Spars and bridles",
      "# Spars",
      "Ash bends and does not snap.",
      "# Bridles",
      "Tie the bridle above the middle.",
      ...ls.filter((l) => l.includes("⟦end of the document⟧")),
    ]);
    const saved = await runAo(["save", file], {});
    expect(saved.exit, saved.text).toBe(0);
    const said = firstUses(saved.text);
    expect(said.map((l) => /note: (.+?) is new/u.exec(l)?.[1])).toEqual(
      expect.arrayContaining(["Title", "Heading 1"]),
    );
    expect(said).toHaveLength(2);
    for (const l of said) {
      expect(l).toMatch(/is new to this document: [^;]*\d pt[^;]*; to give it another look/u);
      expect(l).not.toContain(" was ");
    }
  });

  it("says what a line the file held was, beside a new line of the same style", async () => {
    const file = wordFile("Spars.docx", `${plain("Bridles")}${plain("Tie them above the middle.")}`);
    await runAo(["open", file], {});
    const added = inserted("Tie them above the middle.", "# Spars", "Ash bends and does not snap.");
    editBody(file, (ls) => added(ls.map((l) => l.replace(/^(\{\w+\}) Bridles$/u, "$1 # Bridles"))));
    const saved = await runAo(["save", file], {});
    expect(saved.exit, saved.text).toBe(0);
    const said = firstUses(saved.text);
    expect(said).toHaveLength(1);
    expect(said[0]?.match(/ was /gu)).toHaveLength(1);
    expect(said[0]).toMatch(/\{\w{6}\} was Calibri 11 pt black/u);
  });
});
