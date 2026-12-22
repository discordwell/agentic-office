// What ao pending hands over at the end of the work of what Word will draw wrong in a Word file: words a row of an
// exact height cuts off and a heading left alone at a page's foot, each at its line with what puts it right, also
// after a save that touched neither. One that a later save put right, one the file came with, and words that fit by a
// hair are not handed over.
import { mkdtempSync, rmSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { afterEach, beforeAll, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, inserted, removeCopies } from "./testing/files.ts";
import { wordFile } from "./testing/word.ts";

let dir = "";
beforeAll(() => {
  dir = mkdtempSync(join(tmpdir(), "ao-hand-over-drawn-"));
  return () => rmSync(dir, { recursive: true, force: true });
});
afterEach(removeCopies);

const ao = (...args: string[]): Promise<{ exit: number; text: string }> =>
  runAo(args, { PATH: "", CLAUDE_CODE_SESSION_ID: "kiln", AO_DATA: join(dir, "data") });
const pending = () => ao("pending", "--session", "kiln");
const faults = (text: string): string[] => text.split("\n").filter((l) => l.startsWith("- "));

const line = (t: string): string =>
  `<w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:sz w:val="15"/></w:rPr><w:t xml:space="preserve">${t}</w:t></w:r></w:p>`;
const cell = (...lines: string[]): string =>
  `<w:tc><w:tcPr><w:tcW w:w="2900" w:type="dxa"/></w:tcPr>${lines.map(line).join("")}</w:tc>`;
/** Two columns, each row exactly 16.5 pt high, room for one line of Arial 7.5 pt and not for two. */
const table = (...rows: readonly (readonly string[])[]): string =>
  `<w:tbl><w:tblPr><w:tblW w:w="5800" w:type="dxa"/><w:tblLayout w:type="fixed"/></w:tblPr><w:tblGrid><w:gridCol w:w="2900"/><w:gridCol w:w="2900"/></w:tblGrid>${rows
    .map(([time = "", ...room]) => `<w:tr><w:trPr><w:trHeight w:val="330" w:hRule="exact"/></w:trPr>${cell(time)}${cell(...room)}</w:tr>`)
    .join("")}</w:tbl>`;
const END = line("The kiln is lit at six.");

async function saved(file: string, change: (lines: string[]) => string[]): Promise<string> {
  editBody(file, change);
  const out = await ao("save", file);
  expect({ exit: out.exit, text: out.text }).toMatchObject({ exit: 0 });
  return out.text;
}
const put = (from: string, to: string) => (lines: string[]): string[] => lines.map((l) => l.replace(from, to));
const later = put("lit at six", "lit at seven");
const at = (file: string, words: string): number => bodyLines(file).findIndex((l) => l.includes(words)) + 1;

describe("words a row of an exact height cuts off", () => {
  const opened = async (): Promise<string> => {
    const file = wordFile("Kiln.docx", table(["18:30", "Glazing"], ["19:00", "Firing", "by the wall"]) + END);
    await ao("open", file);
    return file;
  };
  const longer = put("Glazing", "Glazing ¶ with a mask");

  it("are handed over once at their row, though a later save touched other words, and not those the file came with", async () => {
    const file = await opened();
    expect(await saved(file, longer)).toContain("made by this save");
    expect(await saved(file, put("Firing", "The firing"))).toContain("as it did before this save");
    await saved(file, later);
    const [first, second] = [await pending(), await pending()];
    expect(first.exit).toBe(1);
    expect(faults(first.text)).toEqual([
      expect.stringMatching(
        new RegExp(
          `^- body\\.md line ${at(file, "Glazing")}: cell 2 needs 2 lines, [\\d.]+ pt, in a row exactly 16\\.5 pt high: Word cuts off its words below that, though ao look may draw them whole\\. Make the row higher or its words smaller, or merge `,
          "u",
        ),
      ),
    ]);
    expect(second.exit).toBe(0);
  });

  it("are handed over as they stand where a later save rewrote them", async () => {
    const file = await opened();
    await saved(file, longer);
    await saved(file, put("with a mask", "with a mask ¶ and gloves"));
    expect(faults((await pending()).text)).toEqual([expect.stringMatching(/: cell 2 needs 3 lines, /u)]);
  });

  it("are not once their row grows with them", async () => {
    const file = await opened();
    await saved(file, longer);
    await saved(file, (ls) => ls.map((l) => (l.includes("Glazing") ? l.replace(/\[height [^\]]*\]/u, "[height 30 pt]") : l)));
    expect(await pending()).toMatchObject({ exit: 0 });
  });
});

describe("a heading a break leaves alone at a page's foot", () => {
  const BREAK = '<w:p><w:r><w:br w:type="page"/></w:r></w:p>';

  it("is handed over at its line, and not once the break stands before it", async () => {
    const file = wordFile("Kiln.docx", line("Bring gloves.") + BREAK + END);
    await ao("open", file);
    await saved(file, inserted("Bring gloves.", "[Heading 1] Firing"));
    await saved(file, later);
    expect(faults((await pending()).text)).toEqual([
      `- body.md line ${at(file, "Firing")}: the line after the heading starts a new page and leaves the heading alone at the foot of the one before. Put the break before the heading.`,
    ]);
    const other = wordFile("Kiln shed.docx", line("Bring gloves.") + BREAK + END);
    await ao("open", other);
    await saved(other, inserted("Bring gloves.", "[Heading 1] Firing"));
    await saved(other, (ls) => ls.filter((l) => !l.includes("Firing")));
    expect(await pending()).toMatchObject({ exit: 0 });
  });
});
