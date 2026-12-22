// A row's height: a row's line takes [height 143.5 mm] for exactly so high, or [height at least 20 mm], before its
// first "|", and a table's line takes rows 143.5 mm for every row. A save writes w:trHeight (ECMA-376 17.4.81) in
// twentieths of a point with its w:hRule, tracked as a change of the row's properties; a file's heights read back
// the same way, in mm on a metric page and in pt on another, and a missing w:hRule is at least so high, as Word
// reads it.
import { rmSync } from "node:fs";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies, written } from "./testing/files.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const LETTER = "[Letter portrait · margins 72 pt] ⟦end of the document⟧";
const A4 = "[A4 portrait · margins 4.5 mm] ⟦end of the document⟧";

/** A new Word file whose body.md is `lines`, saved, directly or tracked; the save's answer. With `a4`, its page is
 * made A4 by a save before. */
async function made(lines: readonly string[], track = false, a4 = false) {
  const file = written("Labels.docx", new Uint8Array());
  rmSync(file);
  expect((await runAo(["new", file], {})).exit).toBe(0);
  if (a4) {
    editBody(file, (ls) => ls.map((l) => (l.includes("⟦end of the document⟧") ? A4 : l)));
    expect((await runAo(["save", file], {})).exit).toBe(0);
  }
  editBody(file, () => [...lines]);
  const out = await runAo(["save", file, ...(track ? ["--track"] : [])], {});
  return { file, out };
}

/** A Letter file holding a table of a header row and the rows of Ana and Ben, saved; then `edit`, saved. */
async function edited(edit: (lines: string[]) => string[], track: boolean) {
  const table = ["Top.", "| Name | Room |", "| Ana | 4 |", "| Ben | 5 |", LETTER];
  const { file, out: first } = await made(table);
  expect(first.exit).toBe(0);
  editBody(file, edit);
  const out = await runAo(["save", file, ...(track ? ["--track"] : [])], {});
  return { file, out };
}

/** The row line holding `name`, with `lead` before its first "|". */
const lead =
  (name: string, words: string) =>
  (lines: string[]): string[] =>
    lines.map((l) => (l.includes(`| ${name} |`) ? l.replace(/\| /u, `${words} | `) : l));

/** Each row's XML, in order. */
const rows = (file: string): string[] =>
  [...mainXml(file).matchAll(/<w:tr(?:\s[^>]*)?>[\s\S]*?<\/w:tr>/gu)].map((m) => m[0]);
const rowOf = (file: string, name: string): string =>
  rows(file).find((r) => r.includes(`>${name}<`)) ?? "";
/** A row's own w:trHeight, the one a tracked change holds as it was left out. */
const heightIn = (row: string): string | null =>
  /<w:trHeight [^>]*\/>/u.exec(row.replace(/<w:trPrChange\b[\s\S]*?<\/w:trPrChange>/gu, ""))?.[0] ??
  null;
/** The row line whose first cell holds `name`, its own look in [ ] or none. */
const lineOf = (file: string, name: string): string =>
  bodyLines(file).find((l) => new RegExp(`\\| (?:\\[[^\\]]*\\] )?${name} \\|`, "u").test(l)) ?? "";

describe("a new table's rows line", () => {
  for (const track of [false, true]) {
    it(`makes every row exactly 143.5 mm, read back in mm on an A4 page${track ? ", tracked" : ""}`, async () => {
      const lines = [
        "[no header row · rows 143.5 mm] ⟦table⟧",
        "| Odo Pelt ¶ 12 Elm Road |",
        "| Ben Ode ¶ 4 Oak Lane |",
        A4,
      ];
      const { file, out } = await made(lines, track, true);
      expect(out.text).not.toMatch(/Not saved|Not written/u);
      expect(out.exit).toBe(0);
      expect(rows(file).map(heightIn)).toEqual([
        '<w:trHeight w:val="8135" w:hRule="exact"/>',
        '<w:trHeight w:val="8135" w:hRule="exact"/>',
      ]);
      const read = bodyLines(file).filter((l) => /\| (Odo Pelt|Ben Ode) /u.test(l));
      expect(read).toHaveLength(2);
      for (const l of read) expect(l).toMatch(/^\{\w{6}\} \[height 143\.5 mm\] \| /u);
    });
  }
});

describe("a row's height on its line", () => {
  it("writes an old row at least 0.5 in and reads it back in pt on a Letter page", async () => {
    const { file, out } = await edited(lead("Ana", "[height at least 0.5 in]"), false);
    expect(out.text).not.toMatch(/Not saved|Not written/u);
    expect(out.exit).toBe(0);
    expect(heightIn(rowOf(file, "Ana"))).toBe('<w:trHeight w:val="720" w:hRule="atLeast"/>');
    expect(heightIn(rowOf(file, "Ben"))).toBeNull();
    expect(rowOf(file, "Ana")).not.toMatch(/<w:trPrChange\b/u);
    expect(lineOf(file, "Ana")).toMatch(/^\{\w{6}\} \[height at least 36 pt\] \| Ana \|/u);
  });

  it("tracks an old row's new height as a change of its properties that holds them as they were", async () => {
    const { file, out } = await edited(lead("Ana", "[height 30 pt]"), true);
    expect(out.text).not.toMatch(/Not saved|Not written/u);
    expect(out.exit).toBe(0);
    const ana = rowOf(file, "Ana");
    expect(heightIn(ana)).toBe('<w:trHeight w:val="600" w:hRule="exact"/>');
    const was = /<w:trPrChange\b[^>]*w:author="[^"]+"[^>]*>([\s\S]*?)<\/w:trPrChange>/u.exec(ana);
    expect(was?.[1]).toMatch(/^<w:trPr>/u);
    expect(was?.[1]).not.toMatch(/trHeight/u);
    expect(rowOf(file, "Ben")).not.toMatch(/<w:trPrChange\b/u);
  });

  for (const track of [false, true]) {
    it(`gives two rows of one table their own heights in one save${track ? ", tracked" : ""}`, async () => {
      const both = (ls: string[]) => lead("Ben", "[height 2 cm]")(lead("Ana", "[height 30 pt]")(ls));
      const { file, out } = await edited(both, track);
      expect(out.text).not.toMatch(/Not saved|Not written|one place at once/u);
      expect(out.exit).toBe(0);
      expect(heightIn(rowOf(file, "Ana"))).toBe('<w:trHeight w:val="600" w:hRule="exact"/>');
      expect(heightIn(rowOf(file, "Ben"))).toBe('<w:trHeight w:val="1134" w:hRule="exact"/>');
    });
  }

  it("writes the height a new row's line gives", async () => {
    const add = (ls: string[]) =>
      ls.flatMap((l) => (l.includes("| Ben |") ? [l, "[height 2 cm] | Cy | 6 |"] : [l]));
    const { file, out } = await edited(add, false);
    expect(out.text).not.toMatch(/Not saved|Not written/u);
    expect(out.exit).toBe(0);
    expect(heightIn(rowOf(file, "Cy"))).toBe('<w:trHeight w:val="1134" w:hRule="exact"/>');
    expect(heightIn(rowOf(file, "Ben"))).toBeNull();
  });

  it("sets every row of an old table from rows at least 20 mm on its line", async () => {
    const rowsLine = (ls: string[]) =>
      ls.map((l) => l.replace(/^(\{\w{6}\} \[)(?=.*⟦table)/u, "$1rows at least 20 mm · "));
    const { file, out } = await edited(rowsLine, false);
    expect(out.text).not.toMatch(/Not saved|Not written/u);
    expect(out.exit).toBe(0);
    expect(rows(file).map(heightIn)).toEqual(
      Array(3).fill('<w:trHeight w:val="1134" w:hRule="atLeast"/>'),
    );
    for (const name of ["\\*\\*Name\\*\\*", "Ana", "Ben"])
      expect(lineOf(file, name)).toMatch(/\[height at least 56\.7 pt\] \| /u);
  });

  it("refuses a height with no unit and names the forms it takes", async () => {
    const { file, out } = await edited(lead("Ana", "[height 143.5]"), false);
    expect(out.text).toMatch(/\[height 143\.5 mm\] for exactly so high or \[height at least 20 mm\]/u);
    expect(heightIn(rowOf(file, "Ana"))).toBeNull();
  });
});

const cell = (text: string): string =>
  `<w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>${text}</w:t></w:r></w:p></w:tc>`;
const row = (height: string, a: string): string =>
  `<w:tr><w:trPr>${height}</w:trPr>${cell(a)}${cell("x")}</w:tr>`;

describe("a file's row heights", () => {
  const GRID = '<w:tblGrid><w:gridCol w:w="4000"/><w:gridCol w:w="4000"/></w:tblGrid>';
  const ROWS = [
    row('<w:trHeight w:val="2835" w:hRule="exact"/>', "Exact"),
    row('<w:trHeight w:val="567"/>', "Bare"),
    row('<w:trHeight w:val="567" w:hRule="atLeast"/>', "Least"),
    row('<w:trHeight w:val="567" w:hRule="auto"/>', "Auto"),
  ];
  /** An A4 file whose table's rows carry these w:trHeight forms. */
  const file = (): string =>
    wordFile(
      "Heights.docx",
      `<w:tbl><w:tblPr><w:tblW w:w="8000" w:type="dxa"/></w:tblPr>${GRID}${ROWS.join("")}</w:tbl><w:p/>`,
    );

  it("read back exact, at least where w:hRule is missing or atLeast, and not at all where it is auto", async () => {
    const f = file();
    expect((await runAo(["open", f], {})).exit).toBe(0);
    expect(lineOf(f, "Exact")).toMatch(/^\{\w{6}\} \[height 50 mm\] \| Exact \|/u);
    expect(lineOf(f, "Bare")).toMatch(/^\{\w{6}\} \[height at least 10 mm\] \| Bare \|/u);
    expect(lineOf(f, "Least")).toMatch(/^\{\w{6}\} \[height at least 10 mm\] \| Least \|/u);
    expect(lineOf(f, "Auto")).toMatch(/^\{\w{6}\} \| Auto \|/u);
  });

  it("lose a row's height when its line drops the height, and keep the others", async () => {
    const f = file();
    expect((await runAo(["open", f], {})).exit).toBe(0);
    editBody(f, (ls) => ls.map((l) => l.replace("[height 50 mm] | Exact", "| Exact")));
    const out = await runAo(["save", f], {});
    expect(out.text).not.toMatch(/Not saved|Not written/u);
    expect(out.exit).toBe(0);
    expect(heightIn(rowOf(f, "Exact"))).toBeNull();
    expect(heightIn(rowOf(f, "Bare"))).toBe('<w:trHeight w:val="567"/>');
    expect(lineOf(f, "Exact")).toMatch(/^\{\w{6}\} \| Exact \|/u);
  });
});
