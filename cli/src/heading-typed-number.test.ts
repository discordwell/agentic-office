// A heading whose words begin with a typed number, as reports number their sections, written "[Heading 1] 1. Words"
// in a new document, is a Heading 1 of those words, number and all, as "# 1. Words" is: the number is the heading's
// words and not a list's, and the save writes the line. A "1. " line with no tag is still a numbered item.
import { rmSync } from "node:fs";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies, written } from "./testing/files.ts";
import { mainXml } from "./testing/word.ts";

afterEach(removeCopies);

/** A new Word file whose body.md holds `lines` above its end line, saved once; the file and the save's answer. */
async function savedNew(lines: readonly string[]) {
  const file = written("Glimmerdale yearbook.docx", new Uint8Array());
  rmSync(file);
  expect((await runAo(["new", file], {})).exit).toBe(0);
  editBody(file, (ls) => [...lines, ...ls.filter((l) => l.includes("⟦end of the document⟧"))]);
  const out = await runAo(["save", file], {});
  return { file, out };
}

/** Each paragraph's style, whether it is numbered, and its words. */
const paragraphs = (xml: string): string[] =>
  [...xml.matchAll(/<w:p[ >][\s\S]*?<\/w:p>/gu)].map(([p]) => {
    const style = /<w:pStyle w:val="([^"]+)"\/>/u.exec(p)?.[1] ?? "Normal";
    const numbered = p.includes("<w:numPr>") ? " numbered" : "";
    const words = [...p.matchAll(/<w:t(?: [^>]*)?>([^<]*)</gu)].map((t) => t[1]).join("");
    return `${style}${numbered}: ${words}`;
  });

describe("a heading tagged [Heading 1] whose words begin with a typed number", () => {
  it("is written as a Heading 1 of those words, the number kept as typed", async () => {
    const { file, out } = await savedNew([
      "[Title] Glimmerdale yearbook",
      "[Heading 1] 1. Wet months",
      "The meadow flooded twice.",
      "[Heading 1] 2. Dry months",
      "The well ran low in August.",
      "1. Mend the sluice.",
    ]);
    expect(out.exit).toBe(0);
    expect(paragraphs(mainXml(file))).toEqual([
      "Title: Glimmerdale yearbook",
      "Heading1: 1. Wet months",
      "Normal: The meadow flooded twice.",
      "Heading1: 2. Dry months",
      "Normal: The well ran low in August.",
      "ListNumber numbered: Mend the sluice.",
    ]);
    const lines = bodyLines(file);
    expect(lines.some((l) => l.endsWith("} # 1. Wet months"))).toBe(true);
    expect(lines.some((l) => l.endsWith("} # 2. Dry months"))).toBe(true);
  });

  it("keeps the numbers as words where a heading below numbers its section in two parts", async () => {
    const { file, out } = await savedNew([
      "[Title] Glimmerdale yearbook",
      "[Heading 1] 1. Wet months",
      "[Heading 2] 1.1 Early rain",
      "The meadow flooded twice.",
      "[Heading 1] 2. Dry months",
      "The well ran low in August.",
    ]);
    expect(out.exit).toBe(0);
    expect(paragraphs(mainXml(file))).toEqual([
      "Title: Glimmerdale yearbook",
      "Heading1: 1. Wet months",
      "Heading2: 1.1 Early rain",
      "Normal: The meadow flooded twice.",
      "Heading1: 2. Dry months",
      "Normal: The well ran low in August.",
    ]);
  });
});
