// A header or footer that repeats words of the body a save changed, a revision, a date, a title, is named once in the
// receipt with the line to write; written so, it says what the body says. Words that did not stand in both, or that
// still stand in the body, say nothing.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies } from "./testing/files.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const para = (text: string): string => `<w:p><w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;
const table = (rows: readonly (readonly string[])[]): string =>
  `<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid>${(rows[0] ?? []).map(() => '<w:gridCol w:w="3000"/>').join("")}</w:tblGrid>${rows
    .map((r) => `<w:tr>${r.map((t) => `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr>${para(t)}</w:tc>`).join("")}</w:tr>`)
    .join("")}</w:tbl>`;
const REVISIONS = [
  ["Rev", "Date", "Change"],
  ["A", "4 March 2031", "First issue"],
  ["B", "19 April 2031", "Sluice widened"],
];

/** A made-up drawing note with `header` on its pages, laid out. */
async function sluice(body: string, ...header: string[]): Promise<string> {
  const file = wordFile("Sluice.docx", body, header.map(para).join(""));
  expect((await runAo(["open", file], {})).exit).toBe(0);
  return file;
}
async function saved(file: string, from: string, to: string): Promise<string[]> {
  expect(bodyLines(file).join("\n")).toContain(from);
  editBody(file, (ls) => ls.flatMap((l) => l.replace(from, to).split("\n")));
  const out = await runAo(["save", file], {});
  expect(out.exit, out.text).toBe(0);
  return out.text.split("\n").filter((l) => /header-footer\.md lines? .* still say/u.test(l));
}
const header = (file: string): string => readFileSync(join(`${file}.ao`, "header-footer.md"), "utf8");
/** The header's words with the line the receipt gives written in place of its own. */
async function written(file: string, said: string): Promise<string> {
  const line = /write that line as (\{.*)$/u.exec(said)?.[1] ?? "";
  const anchor = line.slice(0, 8);
  writeFileSync(
    join(`${file}.ao`, "header-footer.md"),
    header(file).split("\n").map((l) => (l.startsWith(anchor) ? line : l)).join("\n"),
  );
  const out = await runAo(["save", file], {});
  expect(out.exit, out.text).toBe(0);
  return header(file);
}

describe("a header that repeats what a save changes in the body", () => {
  it("is named once with its line to write, for a revision added under the last one", async () => {
    const file = await sluice(para("Sluice gate") + table(REVISIONS) + para("End of the note."), "LK-207 · Revision B");
    const said = await saved(file, "Sluice widened |", "Sluice widened |\n| C |  | Gate raised |");
    expect(said).toEqual([
      expect.stringMatching(
        /^header-footer\.md line 1 still says "Revision B", where body\.md line 6 now says "C": to change it too, write that line as \{\w{6}\} \[section 1 · header\] LK-207 · Revision C$/u,
      ),
    ]);
    expect(await written(file, said[0] ?? "")).toContain("LK-207 · Revision C");
    expect(await saved(file, "Sluice gate", "Sluice gate, north")).toEqual([]);
  });

  it.each([
    ["its date with it", "LK-207, Rev. B, 19 April 2031", "| C | 2 May 2031 | Gate raised |", "LK-207, Rev. C, 2 May 2031"],
    ["as one word", "LK-207 RevB", "| C | 2 May 2031 | Gate raised |", "LK-207 RevC"],
    ["the date alone", "LK-207 of 19 April 2031", "| C | 2 May 2031 | Gate raised |", "LK-207 of 2 May 2031"],
  ])("a revision added, %s", async (_, was, row, now) => {
    const file = await sluice(table(REVISIONS) + para("End of the note."), was);
    const said = await saved(file, "Sluice widened |", `Sluice widened |\n${row}`);
    expect(said).toHaveLength(1);
    expect(await written(file, said[0] ?? "")).toContain(now);
  });

  it("a revision added at the top of a table that has its newest first", async () => {
    const [head = [], a = [], b = []] = REVISIONS;
    const file = await sluice(table([head, b, a]) + para("End of the note."), "Revision B");
    const row = bodyLines(file).find((l) => l.includes("| Rev |")) ?? "";
    const said = await saved(file, row, `${row}\n| C | 2 May 2031 | Gate raised |`);
    expect(said).toEqual([expect.stringMatching(/"Revision B".* Revision C$/u)]);
  });

  it.each([
    ["a date", "Issued 19 April 2031 at the lock.", "19 April", "2 May", "Sluice gate · 19 April 2031", "Sluice gate · 2 May 2031"],
    ["a version", "Version 1.2 for the keepers", "1.2", "1.3", "Sluice gate, version, Version 1.2", "Sluice gate, version, Version 1.3"],
    ["the title", "Sluice gate", "Sluice gate", "Sluice gate and weir", "LK-207 · Sluice gate", "LK-207 · Sluice gate and weir"],
    ["a title cut short", "Sluice gate and weir", " and weir", "", "Sluice gate and weir · LK-207", "Sluice gate · LK-207"],
  ])("%s changed on its line", async (_, line, from, to, was, now) => {
    const file = await sluice(para(line) + para("The keepers hold the keys."), was);
    const said = await saved(file, from, to);
    expect(said).toHaveLength(1);
    expect(await written(file, said[0] ?? "")).toContain(now);
  });

  it("a revision changed in its cell, beside the word for it", async () => {
    const file = await sluice(table([["Drawing", "LK-207"], ["Revision", "B"]]) + para("End."), "LK-207 · Rev B");
    const said = await saved(file, "| B |", "| C |");
    expect(said).toEqual([expect.stringMatching(/"Rev B".* LK-207 · Rev C$/u)]);
  });

  it("two lines that repeat the same words are named together", async () => {
    const file = await sluice(para("Sluice gate") + para("The weir."), "Sluice gate", "LK-207 · Sluice gate");
    expect(await saved(file, "Sluice gate", "Sluice gates")).toEqual([
      expect.stringMatching(
        /^header-footer\.md lines 1, 2 still say "Sluice gate", where body\.md line 1 now says "Sluice gates": to change them too, write line 1 as \{\w{6}\} .* Sluice gates$/u,
      ),
    ]);
  });
});

describe("no line is named", () => {
  const NOTE = table(REVISIONS) + para("The sluice opens at 6 in the morning, by the keeper of the north lock.");
  it.each([
    ["for words the header does not have", "LK-207 · Revision A", "Sluice widened |", "Sluice widened |\n| C |  | Gate raised |"],
    ["for a word both have by chance", "The keeper of the lock", "north lock", "south lock"],
    ["for a short number", "Lock 6", "opens at 6", "opens at 7"],
    ["for a row added in the middle", "Revision B", "First issue |", "First issue |\n| A2 |  | Typing |"],
    ["for a letter under another heading", "Block B", "Sluice widened |", "Sluice widened |\n| C |  | Gate raised |"],
  ])("%s", async (_, head, from, to) => {
    const file = await sluice(NOTE, head);
    expect(await saved(file, from, to)).toEqual([]);
  });

  it("for a date that still stands in the body", async () => {
    const file = await sluice(
      para("Issued 19 April 2031.") + para("The gate was measured on 19 April 2031 at low water."),
      "Sluice gate · 19 April 2031",
    );
    expect(await saved(file, "Issued 19 April", "Issued 2 May")).toEqual([]);
  });

  it("where the same save changes the header too", async () => {
    const file = await sluice(table(REVISIONS) + para("End."), "LK-207 · Revision B");
    writeFileSync(join(`${file}.ao`, "header-footer.md"), header(file).replace("Revision B", "Revision C"));
    expect(await saved(file, "Sluice widened |", "Sluice widened |\n| C |  | Gate raised |")).toEqual([]);
  });
});
