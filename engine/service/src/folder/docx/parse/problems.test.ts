// A line that parses as nothing is line_unparsed, an unclosed marker markup_unclosed, a malformed anchor
// anchor_unknown with the nearest anchor the file had. Comparing a line with its base is the diff's, not these.
import type { FolderFile } from "@agentic-office/contracts/folder";
import type { Sha256 } from "@agentic-office/types";
import { describe, expect, it } from "vitest";
import { parseFolderFile } from "./file.ts";

const BASE = [
  "{a9x3tc} [Title] Notice of stormwater fee change",
  "{q8c2hx} - ⟨(b)⟩ Lots of 5,000 square feet or more pay the base fee.",
  "{w1r0ab} | Single-family | $6.50 | $7.25 |",
  "{c2v6jd} File an appeal within 30 days.",
].join("\n");
const FILE: FolderFile = {
  path: "body.md",
  editable: true,
  why: null,
  text: `${BASE}\n`,
  sha256: "0" as Sha256,
};

type Code = "line_unparsed" | "anchor_unknown" | "markup_unclosed";
const PLANTED: readonly (readonly [string, Code])[] = [
  ["{a9x3tc}Notice of stormwater fee change", "line_unparsed"],
  ["{a9x3tc}+continued", "line_unparsed"],
  ["{a9x3tc}x+ y", "line_unparsed"],
  ["| Duplex | $6.80", "line_unparsed"],
  ["{w1r0ab} | Single-family | $6.50 | $7.25", "line_unparsed"],
  ["{w1r0ab} | Single-family | $6.50 | $7.25|", "line_unparsed"],
  ["| Duplex", "line_unparsed"],
  ["{c2v6jd}+ a + line whose block is not above it", "line_unparsed"],
  ["{a9x3t} Notice", "anchor_unknown"],
  ["{a9x3tcc} Notice", "anchor_unknown"],
  ["{A9X3TC} Notice", "anchor_unknown"],
  ["{a9x3tl} Notice", "anchor_unknown"],
  ["{abc} Notice", "anchor_unknown"],
  ["{0} Notice", "anchor_unknown"],
  ["{ilou12} Notice", "anchor_unknown"],
  ["{a9x3tc1} Notice", "anchor_unknown"],
  ["{c2v6jdc2v6jd} File an appeal", "anchor_unknown"],
  ["{c2v6jd} See ⟦field REF", "markup_unclosed"],
  ["{c2v6jd} File an <u>appeal within 30 days.", "markup_unclosed"],
  ["{c2v6jd} File an appeal</u> within 30 days.", "markup_unclosed"],
  ["{c2v6jd} x<sup>2 within 30 days.", "markup_unclosed"],
  ["{c2v6jd} See the [appeals page](https://tolvey.example/appeals", "markup_unclosed"],
  ["{c2v6jd} # ⟨2. How to appeal", "markup_unclosed"],
  ["- ⟨(c Lots on county land are exempt.", "markup_unclosed"],
  ["{w1r0ab} | ⟦field REF | $6.50 | $7.25 |", "markup_unclosed"],
  ["A new paragraph with H<sub>2 in it.", "markup_unclosed"],
  ["{c2v6jd} as the note[^1 says", "markup_unclosed"],
  ["{c2v6jd} [**bold** words](https://x", "markup_unclosed"],
  ["{w1r0ab} | <u>Single-family | $6.50 | $7.25 |", "markup_unclosed"],
  ["{a9x3tc} [Title] Notice of ⟦hidden text: stormwater", "markup_unclosed"],
];

describe("problems of a planted line", () => {
  it.each(PLANTED)("problem: %s gives %s", (line, code) => {
    const text = `${BASE.split("\n").slice(0, 2).join("\n")}\n${line}\n`;
    const read = parseFolderFile(FILE, text);
    expect(read.problems.map((p) => [p.code, p.at?.line])).toEqual([[code, 3]]);
  });

  it("a malformed anchor is answered with the nearest anchor the file had", () => {
    const read = parseFolderFile(FILE, "{a9x3t} Notice of stormwater fee change\n");
    expect(read.problems[0]?.instead).toBe("{a9x3tc} Notice of stormwater fee change");
  });

  it("a line in any of the notation's forms gives no problem", () => {
    const lines = [
      ...BASE.split("\n"),
      "{c2v6jd}+ the rest of a long block",
      '  ↳ comment #3 by Legal on "within 30 days": Check against ordinance 14-220',
      "Rates * 1.1 apply, and a new line has no anchor.",
      "{+} - A new item written with {+}",
      "| Duplex | $6.80 | $7.40 |",
    ];
    const read = parseFolderFile(FILE, `${lines.join("\n")}\n`);
    expect(read.problems).toEqual([]);
    expect(read.lines.map((l) => l.kind)).toEqual([
      "block",
      "block",
      "row",
      "block",
      "attach",
      "block",
      "block",
      "row",
    ]);
    expect(read.notes).toEqual([{ note: "anchor_braces", at: { file: "body.md", line: 8 } }]);
  });
});
