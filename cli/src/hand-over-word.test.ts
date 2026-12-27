// What ao pending hands over of a Word file at the end of the work: a table the saves left with columns off the page,
// and a field they left pointing at nothing, each with its line and what to write, also when a later save touched
// neither. One the file came with, one put right since and a table that only stands out a little are not named.
import { mkdirSync, mkdtempSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { afterEach, beforeAll, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies } from "./testing/files.ts";
import { wordFile } from "./testing/word.ts";

let dir = "";
beforeAll(() => {
  dir = mkdtempSync(join(tmpdir(), "ao-hand-over-word-"));
  return () => rmSync(dir, { recursive: true, force: true });
});
afterEach(removeCopies);

const ao = (...args: string[]): Promise<{ exit: number; text: string }> =>
  runAo(args, { PATH: "", CLAUDE_CODE_SESSION_ID: "crate", AO_DATA: join(dir, "data") });
const pending = () => ao("pending", "--session", "crate");
const faults = (text: string): string[] => text.split("\n").filter((l) => l.startsWith("- "));

const run = (t: string): string => `<w:r><w:t xml:space="preserve">${t}</w:t></w:r>`;
const para = (t: string): string => `<w:p>${run(t)}</w:p>`;
const field = (instr: string, result: string): string =>
  `<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> ${instr} </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>${run(result)}<w:r><w:fldChar w:fldCharType="end"/></w:r>`;
const ROWS = [["Crate", "Pears", "Plums"], ["Low shelf", "12", "9"], ["High shelf", "7", "15"]];
/** A table of three columns, each of this many points, on an A4 page whose text is 451 pt wide. */
const table = (points: number): string =>
  `<w:tbl><w:tblPr><w:tblW w:w="${points * 60}" w:type="dxa"/><w:tblLayout w:type="fixed"/></w:tblPr><w:tblGrid>${`<w:gridCol w:w="${points * 20}"/>`.repeat(3)}</w:tblGrid>${ROWS.map((r) => `<w:tr>${r.map((c) => `<w:tc><w:tcPr><w:tcW w:w="${points * 20}" w:type="dxa"/></w:tcPr>${para(c)}</w:tc>`).join("")}</w:tr>`).join("")}</w:tbl>`;
const END = para("Count again after the frost.");

/** The file's lines written over and saved. */
async function saved(file: string, change: (line: string) => string | null): Promise<string> {
  editBody(file, (ls) => ls.flatMap((l) => change(l) ?? []));
  const out = await ao("save", file);
  expect({ exit: out.exit, text: out.text }).toMatchObject({ exit: 0 });
  return out.text;
}
const lineWith = (file: string, words: string): number => bodyLines(file).findIndex((l) => l.includes(words)) + 1;
const later = (l: string): string => l.replace("after the frost", "after the first frost");

describe("a table with columns off the page", () => {
  const widths = (points: number) => (l: string) => l.replace(/widths \d+ pt, \d+ pt, \d+ pt/u, `widths ${points} pt, ${points} pt, ${points} pt`);

  it("is handed over once with its line and widths that fit, though a later save touched other words", async () => {
    const file = wordFile("Crates.docx", table(150) + END);
    await ao("open", file);
    await saved(file, widths(260));
    await saved(file, later);
    const [first, second] = [await pending(), await pending()];
    expect(first.exit).toBe(1);
    expect(faults(first.text)).toEqual([
      expect.stringMatching(
        new RegExp(
          `^- body\\.md line ${lineWith(file, "⟦table")}, the table: it is 780 pt wide where the page's text is 451 pt, so its last column runs off the page\\. \\[widths `,
          "u",
        ),
      ),
    ]);
    expect(second.exit).toBe(0);
  });

  it("is not where a save fitted it since, where it stands out a little, or where the file came with it", async () => {
    const file = wordFile("Crates.docx", table(150) + END);
    await ao("open", file);
    await saved(file, widths(260));
    await saved(file, widths(156));
    expect((await pending()).exit).toBe(0);
    const came = wordFile("Crates kept.docx", table(260) + END);
    await ao("open", came);
    await saved(came, later);
    expect((await pending()).exit).toBe(0);
  });
});

describe("a total that a save left untrue", () => {
  const SUMS = [["Shelf", "Crates"], ["Low", "12"], ["High", "7"], ["In all", "19"]];
  const sums = `<w:tbl><w:tblPr><w:tblW w:w="4000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid>${SUMS.map((r) => `<w:tr>${r.map((c) => `<w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/></w:tcPr>${para(c)}</w:tc>`).join("")}</w:tr>`).join("")}</w:tbl>`;
  /** The lines handed over once the high shelf has 9 crates, and the first table's columns are this wide. */
  async function left(points: number, session = "crate"): Promise<string[]> {
    const file = wordFile("Crates.docx", table(150) + END + sums + para("Counted in June."));
    const own = (...args: string[]) => runAo(args, { PATH: "", CLAUDE_CODE_SESSION_ID: session, AO_DATA: join(dir, "data") });
    await own("open", file);
    editBody(file, (ls) => ls.map((l) => l.replace("widths 150 pt, 150 pt, 150 pt", `widths ${points} pt, ${points} pt, ${points} pt`).replace("| High | 7 |", "| High | 9 |")));
    expect((await own("save", file)).exit).toBe(0);
    return faults((await own("pending", "--session", session)).text);
  }

  it("is handed over beside a table that the same save left off the page", async () => {
    expect(await left(260)).toEqual([expect.stringMatching(/^- body\.md line 10 \("In all \| 19"\): "19" was the sum of .* and no longer is: they add up to 21\./u), expect.stringContaining("runs off the page")]);
  });

  it("is not where a file that was there with the request gives its figures so", async () => {
    const [copies, given] = [join(dir, "data", "copies", "crate-9"), join(dir, "given")];
    for (const d of [copies, given]) mkdirSync(d, { recursive: true });
    writeFileSync(join(given, "counts.csv"), "Shelf,Crates\nLow,12\nHigh,9\nIn all,19\n");
    writeFileSync(join(copies, "in"), `${given}\n`);
    writeFileSync(join(copies, "at"), "");
    expect(await left(150, "crate-9")).toEqual([]);
  });
});

describe("a field that points at what a save took out", () => {
  const CAPTION = `<w:p>${run("Table ")}<w:bookmarkStart w:id="20" w:name="_Ref1"/>${field("SEQ Table \\* ARABIC", "1")}<w:bookmarkEnd w:id="20"/>${run(": Fruit by shelf")}</w:p>`;
  const SEE = `<w:p>${run("As Table ")}${field("REF _Ref1 \\h", "1")}${run(" shows, the low shelf holds more pears.")}</w:p>`;
  const STALE = `<w:p>${run("See ")}${field("REF _Ref9 \\h", "Table 9")}${run(".")}</w:p>`;
  const opened = async (): Promise<string> => {
    const file = wordFile("Fruit.docx", CAPTION + table(150) + SEE + STALE + END);
    await ao("open", file);
    return file;
  };
  const uncaptioned = (l: string): string | null => (l.includes("Fruit by shelf") ? null : l);

  it("is handed over with its line, though a later save touched other words; the one the file came with is not", async () => {
    const file = await opened();
    await saved(file, uncaptioned);
    await saved(file, later);
    const held = await pending();
    expect(held.exit).toBe(1);
    expect(faults(held.text)).toEqual([
      `- body.md line ${lineWith(file, "As Table")}: its ⟦field REF⟧ points at what a save took out, and Word prints "Error! Reference source not found." there. Write the words it should show in its place, or delete it.`,
    ]);
  });

  it("is not once words stand in its place", async () => {
    const file = await opened();
    await saved(file, uncaptioned);
    await saved(file, (l) => (l.includes("As Table") ? l.replace(/As Table ⟦field REF[^⟧]*⟧/u, "As the table") : l));
    expect((await pending()).exit).toBe(0);
  });
});
