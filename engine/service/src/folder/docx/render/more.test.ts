// A block longer than 1,800 characters: its rest goes on `more` lines cut at a sentence's end, no line passes 2,000
// characters, and the parser joins the lines with one space into the block's text again.
import type { Sha256 } from "@agentic-office/types";
import { describe, expect, it } from "vitest";
import { parseFolderFile } from "../parse/file.ts";
import { anchoredLines, blockContent } from "./lines.ts";
import { charsOf, textBlock } from "./testing/index.ts";

const SENTENCE =
  "Lots of 5,000 square feet or more pay the base fee plus $1.10 per 1,000 square feet. ";

describe("more lines", () => {
  it("a long block is cut at sentence ends and read back whole", () => {
    const text = SENTENCE.repeat(60).trimEnd();
    const b = textBlock("k3f9am", [{ t: "text", text, marks: [] }]);
    const ctx = { styleMarks: new Map(), defaults: new Map([["", "Normal"]]), byAnchor: new Map() };
    const lines = anchoredLines(b.anchor, blockContent(b, ctx));
    expect(lines.length).toBeGreaterThan(2);
    expect(lines.slice(1).every((l) => l.startsWith("{k3f9am}+ "))).toBe(true);
    expect(lines.every((l) => Array.from(l).length <= 2000)).toBe(true);
    expect(lines.slice(0, -1).every((l) => l.endsWith("."))).toBe(true);
    const file = { path: "body.md", editable: true, why: null, text: "", sha256: "0" as Sha256 };
    const read = parseFolderFile(file, `${lines.join("\n")}\n`);
    expect(read.problems).toEqual([]);
    expect(read.lines).toHaveLength(1);
    const line = read.lines[0];
    expect(line?.kind === "block" ? charsOf(line.text) : null).toEqual(charsOf(b.inline));
  });
});
