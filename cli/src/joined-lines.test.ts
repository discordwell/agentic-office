// A line that holds another line's anchor in its words, where one line ran into the next, holds both lines: the save
// neither writes the second's anchor and tags into the first as words nor deletes the second, and it names the line.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, removeCopies } from "./testing/files.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const para = (t: string): string => `<w:p><w:r><w:t>${t}</w:t></w:r></w:p>`;
/** Each paragraph's words, in order. */
const paragraphs = (file: string): string[] =>
  mainXml(file)
    .split("</w:p>")
    .map((p) => [...p.matchAll(/<w:t(?: [^>]*)?>([^<]*)<\/w:t>/gu)].map((m) => m[1]).join(""))
    .filter((t) => t !== "");

describe("a line that ran into the next", () => {
  it("is held with the anchor it holds, both paragraphs stay, and no anchor is written as words", async () => {
    const file = wordFile(
      "Services.docx",
      `${para("Tree work by quote.")}${para("Aeration in September.")}${para("Storm cleanup.")}`,
    );
    await runAo(["open", file], {});
    editBody(file, (ls) => {
      const at = ls.findIndex((l) => l.includes("Tree work"));
      const next = ls[at + 1] ?? "";
      return ls.flatMap((l, k) => (k === at ? [`${l}${next}`] : k === at + 1 ? [] : [l]));
    });
    const saved = await runAo(["save", file], {});
    expect(saved.exit).toBe(1);
    expect(saved.text).toContain("stands inside this line's words");
    expect(paragraphs(file)).toEqual([
      "Tree work by quote.",
      "Aeration in September.",
      "Storm cleanup.",
    ]);
  });
});
