// What is typed in a Word file's folder in signs and words of other programs, as Markdown's, HTML's and the names people
// use for a look, put in the folder's own form before a save reads it.
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import type { Paths } from "@agentic-office/host/state";
import { expect, it } from "vitest";
import { overEmptyLine } from "./first-line.ts";
import { wordLooksRead } from "./word-looks.ts";
import { wordRowsRead } from "./word-rows.ts";
import { wordSignsRead } from "./word-signs.ts";

type Files = ReadonlyMap<string, string>;
const STYLES = "no marker   Normal · Calibri 11 · 8 pt after · 2 lines\n[Quote]     Calibri 11 italic · 1 line\n";
const END = "[A4 portrait · margins 72 pt] ⟦end of the document⟧";
const FIRST = "{aaaaa1} Kelp is cut in May.";
/** The lines a save reads where `lines` were typed under the text's first, and what it says of them. */
function read(by: (p: Paths, base: Files) => string[], lines: readonly string[], first = FIRST): { readonly lines: string[]; readonly said: string } {
  const folder = mkdtempSync(join(tmpdir(), "ao-typed-"));
  try {
    const base = new Map([["body.md", `${first}\n${END}\n`], ["styles.md", STYLES]]);
    writeFileSync(join(folder, "body.md"), `${[first, ...lines, END].join("\n")}\n`);
    writeFileSync(join(folder, "styles.md"), STYLES);
    const said = by({ folder } as Paths, base).join("\n");
    return { lines: readFileSync(join(folder, "body.md"), "utf8").trimEnd().split("\n").slice(1, -1), said };
  } finally {
    rmSync(folder, { recursive: true });
  }
}

it("bullets, a line of dashes, a quotation's >, a fence, \\pagebreak, HTML's names and boxes to tick are read in the folder's form, and that is said", async () => {
  for (const [what, typed, reads] of [
    ["an item's bullet", ["• A hook", "* A creel", "  ◦ A lid"], ["- A hook", "- A creel", "  - A lid"]],
    ["a line of dashes, as a rule", ["---"], ["[bottom rule]"]],
    ["a quotation's >, and a fence", ["> Cut it low.", "```text", "a creel a day", "```"], ["[Quote] Cut it low.", "a creel a day"]],
    ["a page break on a line of its own", ["\\pagebreak", "Laver is boiled."], ["[page break before] Laver is boiled."]],
    ["HTML's names of letters and its marks", ["Salt &amp; sun &pound;3, <strong>not</strong> <em>now</em>"], ["Salt & sun £3, **not** *now*"]],
    ["boxes to tick, and no comment", ["- [ ] Tie the boat", "- [x] Rinse it", "<!-- better? -->"], ["☐ Tie the boat", "☒ Rinse it"]],
  ] as const) {
    const r = read(wordSignsRead, typed);
    expect(r.lines.filter((l) => l !== ""), what).toEqual(reads);
    expect(r.said, what).not.toBe("");
  }
});

it("a remark's lone star, a sign the text itself uses and one typed as words stay as typed", async () => {
  for (const [what, typed, first] of [
    ["a remark's lone star", ["* Not on a Sunday"], FIRST],
    ["a sign the text itself uses", ["• A hook", "• A creel"], "{aaaaa1} • A knife"],
    ["a sign typed as words", ["Type &amp;amp; or \\<br>"], FIRST],
  ] as const) {
    const r = read(wordSignsRead, typed, first);
    expect(r.lines, what).toEqual(typed.map((l) => l.replace("&amp;amp;", "&amp;")));
  }
});

it("the names people use for a look are read as the folder's own words, and told", async () => {
  for (const [typed, reads] of [
    ["center", "[centered]"],
    ["align: right", "[right-aligned]"],
    ["justify", "[justified]"],
    ["red", "[colour FF0000]"],
    ["highlighted", "[highlight yellow]"],
    ["space after 12 pt", "[12 pt after]"],
    ["line spacing 1.5", "[line 1.5]"],
    ["indent 0.5 in", "[indent 36 pt]"],
    ["hanging indent 1 cm", "[hanging 28.35 pt]"],
    ["font: Georgia, 14 pt", "[Georgia 14 pt]"],
    ["new page", "[page break before]"],
    ["border bottom", "[bottom rule]"],
    ["size 14, bold, center", "[14 pt · bold · centered]"],
    ["space before 6 pt, space after 9 pt", "[6 pt before · 9 pt after]"],
  ] as const) {
    const r = read(wordLooksRead, [`[${typed}] Floats go on last.`]);
    expect(r.lines, typed).toEqual([`${reads} Floats go on last.`]);
    expect(r.said, typed).toContain(`\`[${typed}]\` read as \`${reads}\``);
  }
});

it("a style's name, a font's and the folder's own words in [ ] stay", async () => {
  for (const typed of ["Quote", "Red", "Rockwell Extra Bold 14 pt", "12 pt after"]) {
    expect(read(wordLooksRead, [`[${typed}] Floats.`]), typed).toEqual({ lines: [`[${typed}] Floats.`], said: "" });
  }
});

it("rows typed with no bar at their ends are rows", () => {
  const r = read(wordRowsRead, ["Berth | Width", "--- | ---", "North | 4 m"]);
  expect(r.lines.filter((l) => !/^\|? ?-/u.test(l))).toEqual(["| Berth | Width |", "| North | 4 m |"]);
});

it("the one empty line of a new file gives its place to the first line typed under it, and stays in a file that held words", () => {
  const body = (...lines: string[]): Files => new Map([["body.md", `${[...lines, END].join("\n")}\n`]]);
  const now = (...lines: string[]): string | undefined => overEmptyLine(body("{aaaaa1} "), body("{aaaaa1} ", ...lines)).get("body.md");
  expect(now("[Title] Goose fair", "Bring a basket.")?.split("\n").filter((l) => l !== "")).toEqual(["{aaaaa1} [Title] Goose fair", "Bring a basket.", END]);
  expect(now("| Goose | Weight |")?.split("\n").filter((l) => l !== "")).toEqual(["| Goose | Weight |", END]);
  expect(overEmptyLine(body("{aaaaa1} ", "{aaaaa2} Goose fair"), body("{aaaaa1} ", "Bring a basket.", "{aaaaa2} Goose fair")).size).toBe(0);
});
