// A line copied with its anchors on a slide the deck has is a new line: an anchor names one unit, whose own line stays
// where it stood, so a table row copied below the last, a column copied beside itself, a list line and a text box each
// add to the slide and take nothing from it. A chart's series go by name, so a second line of one name is refused.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { DEFAULT_LIMITS, openPackage, partXml } from "@agentic-office/service/core";
import { afterEach, describe, expect, it } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const GO = "93C47D";

/** A deck with a list on slide 2, a table on slide 3 whose first row is filled, and a chart on slide 4. */
async function deck(name: string): Promise<string> {
  const file = written(name, new Uint8Array());
  rmSync(file);
  expect((await ao("new", file)).exit).toBe(0);
  const slide = (n: string, ...lines: string[]): void =>
    writeFileSync(join(`${file}.ao`, "slides", `${n}.md`), ['# slide · layout "Title and Content"', ...lines, ""].join("\n"));
  slide("01a", "title: Hedge plants", "content:", "  • Betony by the gate", "  • Tansy by the wall");
  slide("01b", "title: Counts", "content: table", "  | plant | may | june |", "  | betony | 41 | 38 |", "  | tansy | 90 | 95 |", "  | teasel | 12 | 16 |");
  slide("01c", "title: By month", "content: chart column", "  categories: may · june", '  series "betony": 41 · 38', '  series "tansy": 90 · 95');
  expect((await ao("save", file)).exit).toBe(0);
  const path = slidePath(file, 3);
  const text = readFileSync(path, "utf8");
  const cells = [...(text.split("\n").find((l) => l.includes("betony")) ?? "").matchAll(/\{([a-z0-9]+)\}/gu)].map((m) => m[1] ?? "");
  writeFileSync(path, text.replace(/^(\{[a-z0-9]+\} content · table [^\n]*)$/mu, `$1 · cell fills ${cells.map((a) => `{${a}} ${GO}`).join(", ")}`));
  expect((await ao("save", file)).exit).toBe(0);
  return file;
}

/** Slide n's lines rewritten. */
function lines(file: string, n: number, to: (ls: string[]) => string[]): void {
  const path = slidePath(file, n);
  writeFileSync(path, to(readFileSync(path, "utf8").split("\n")).join("\n"));
}

/** The line that holds `words`, copied after the line that holds `below`, through `edit`. */
const copiedBelow =
  (words: string, below: string, edit: (l: string) => string) =>
  (ls: string[]): string[] => {
    const at = ls.findIndex((l) => l.includes(below));
    return [...ls.slice(0, at + 1), edit(ls.find((l) => l.includes(words)) ?? ""), ...ls.slice(at + 1)];
  };

function xmlOf(file: string, n: number): string {
  const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["presentation"]);
  const read = opened.ok ? partXml(opened.doc, `/ppt/slides/slide${n}.xml`) : null;
  return read?.ok === true ? read.xml.text : "";
}
const wordsIn = (xml: string): string => [...xml.matchAll(/<a:t>([^<]*)<\/a:t>/gu)].map((t) => t[1] ?? "").join("");

/** The saved table's rows on slide n: each cell's words, with its own fill where it has one. */
const rows = (file: string, n: number): string[] =>
  [...xmlOf(file, n).matchAll(/<a:tr\b.*?<\/a:tr>/gsu)].map((r) =>
    [...r[0].matchAll(/<a:tc\b.*?<\/a:tc>/gsu)]
      .map(([c]) => {
        const own = /<a:tcPr\b.*?<\/a:tcPr>/su.exec(c)?.[0] ?? "";
        const fill = /srgbClr val="([0-9A-F]{6})"/u.exec(own)?.[1];
        return `${wordsIn(c)}${fill === undefined ? "" : ` ${fill}`}`;
      })
      .join(" | "),
  );
/** The saved slide's paragraphs with words. */
const paragraphs = (file: string, n: number): string[] =>
  [...xmlOf(file, n).matchAll(/<a:p>.*?<\/a:p>/gsu)].map((p) => wordsIn(p[0])).filter((t) => t !== "" && !/^\d+$/u.test(t));

describe("a line copied with its anchors on its slide", () => {
  it("adds a table row with the copied row's look, and the row it was copied from stays where it stood", async () => {
    const file = await deck("Hedge rows.pptx");
    lines(file, 3, copiedBelow("betony", "teasel", (l) => l.replace("betony", "orpine")));
    const s = await ao("save", file);
    expect(rows(file, 3)).toEqual([
      "plant | may | june",
      `betony ${GO} | 41 ${GO} | 38 ${GO}`,
      "tansy | 90 | 95",
      "teasel | 12 | 16",
      `orpine ${GO} | 41 ${GO} | 38 ${GO}`,
    ]);
    expect(s.text).toContain('row added: "orpine | 41 | 38"');
    expect(s.text).not.toContain("Words and places this save took out");
    expect(s.exit).toBe(0);
  });

  it("keeps the row as the folder showed it for the unit where the changed copy stands above it", async () => {
    const file = await deck("Hedge rows above.pptx");
    lines(file, 3, copiedBelow("betony", "plant", (l) => l.replace("betony", "orpine")));
    expect((await ao("save", file)).text).toContain('row added: "orpine | 41 | 38"');
    expect(rows(file, 3).map((r) => r.split(" ")[0])).toEqual(["plant", "orpine", "betony", "tansy", "teasel"]);
  });

  it("adds a column with the copied column's look", async () => {
    const file = await deck("Hedge columns.pptx");
    lines(file, 3, (ls) =>
      ls.map((l) => (l.trimStart().startsWith("|") ? l.replace(/(\| \{[a-z0-9]+\} )(\S+) \|$/u, "$1$2 $1n$2 |") : l)),
    );
    const s = await ao("save", file);
    expect(rows(file, 3)).toEqual([
      "plant | may | june | njune",
      `betony ${GO} | 41 ${GO} | 38 ${GO} | n38 ${GO}`,
      "tansy | 90 | 95 | n95",
      "teasel | 12 | 16 | n16",
    ]);
    expect(s.exit).toBe(0);
  });

  it("adds a list line whichever of the two was changed", async () => {
    const file = await deck("Hedge list.pptx");
    lines(file, 2, copiedBelow("Betony", "Tansy", (l) => l.replace("Betony", "Orpine")));
    expect((await ao("save", file)).exit).toBe(0);
    expect(paragraphs(file, 2)).toEqual(["Hedge plants", "Betony by the gate", "Tansy by the wall", "Orpine by the gate"]);
  });

  it("adds a text box, and the one it was copied from keeps its words and place", async () => {
    const file = await deck("Hedge boxes.pptx");
    lines(file, 2, (ls) => ls.flatMap((l) => (l.startsWith("notes") ? ["text box · x 1.00 y 4.00 w 5.00 h 0.60: Lovage in pots", l] : [l])));
    expect((await ao("save", file)).exit).toBe(0);
    lines(file, 2, copiedBelow("Lovage", "Lovage", (l) => l.replace("y 4.00", "y 5.00").replace("Lovage", "Betony")));
    const s = await ao("save", file);
    expect(s.exit).toBe(0);
    const now = readFileSync(slidePath(file, 2), "utf8");
    expect(now).toMatch(/text box · x 1\.00 y 4\.00 [^\n]*: Lovage in pots/u);
    expect(now).toMatch(/text box · x 1\.00 y 5\.00 [^\n]*: Betony in pots/u);
    expect(s.text).toMatch(/line \d+: \{[a-z0-9]+\} is the anchor of another line's piece: this line is read as a new piece's/u);
  });

  it("leaves a slide's own lines when a new slide before it holds copies of them", async () => {
    const file = await deck("Hedge slides.pptx");
    const copied = readFileSync(slidePath(file, 2), "utf8").split("\n").filter((l) => l.includes("•"));
    writeFileSync(
      join(`${file}.ao`, "slides", "01a.md"),
      ['# slide · layout "Title and Content"', "title: Again", "content:", ...copied, ""].join("\n"),
    );
    const s = await ao("save", file);
    expect(s.exit).toBe(0);
    expect(readFileSync(slidePath(file, 2), "utf8")).toMatch(/• Betony by the gate\n.*• Tansy by the wall/u);
    expect(readFileSync(slidePath(file, 3), "utf8")).toMatch(/• Betony by the gate\n.*• Tansy by the wall/u);
  });

  it("refuses a second series line of one name with what to write, and the first keeps its values", async () => {
    const file = await deck("Hedge chart.pptx");
    lines(file, 4, copiedBelow('"betony"', '"tansy"', (l) => l.replace("41", "47")));
    const s = await ao("save", file);
    expect(s.exit).toBe(1);
    expect(s.text).toContain('a second series named "betony": a chart\'s series go by their names, so give a new one a name of its own');
    expect(readFileSync(slidePath(file, 4), "utf8")).toMatch(/"betony": 41 · 38.*\n.*"tansy": 90 · 95.*\n.*"betony": 47 · 38/u);
    lines(file, 4, (ls) => ls.map((l) => (l.includes("47") ? l.replace("betony", "orpine") : l)));
    expect((await ao("save", file)).exit).toBe(0);
    expect(readFileSync(slidePath(file, 4), "utf8")).toMatch(/series "betony": 41 · 38.*\n.*series "tansy": 90 · 95.*\n.*series "orpine": 47 · 38/u);
  });
});
