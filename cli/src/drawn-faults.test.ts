// What Word draws wrong that a save made, named in its receipt at the line it is on: words a row of an exact height
// cuts off (Word draws such a row at its height, whatever its cell holds), and a heading a page break right after it
// leaves alone at the foot of a page.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, inserted, removeCopies } from "./testing/files.ts";
import { editStyles, mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const HEAD = "Word will draw these wrong, made by this save:";

/** A cell's paragraph as a timetable writes it: Arial 7.5 pt, no space before or after, single lines. */
const para = (text: string): string =>
  `<w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/></w:pPr>${
    text === ""
      ? ""
      : `<w:r><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:sz w:val="15"/></w:rPr><w:t xml:space="preserve">${text}</w:t></w:r>`
  }</w:p>`;
const cell = (w: number, paras: readonly string[], merge = ""): string =>
  `<w:tc><w:tcPr><w:tcW w:w="${w}" w:type="dxa"/>${merge}</w:tcPr>${paras.map(para).join("")}</w:tc>`;
/** A row exactly 330 twips (16.5 pt) high: a time, a free room, and the second room's cell. */
const row = (time: string, second: string): string =>
  `<w:tr><w:trPr><w:trHeight w:val="330" w:hRule="exact"/></w:trPr>${cell(900, [time])}${cell(2900, [""])}${second}</w:tr>`;
/** Watch takes the second room from 19:00 to 20:30, its two lines in three merged rows of 16.5 pt. */
const TIMETABLE = `<w:p><w:r><w:t>Wednesday</w:t></w:r></w:p><w:tbl><w:tblPr><w:tblW w:w="6700" w:type="dxa"/><w:tblLayout w:type="fixed"/></w:tblPr><w:tblGrid><w:gridCol w:w="900"/><w:gridCol w:w="2900"/><w:gridCol w:w="2900"/></w:tblGrid>${[
  row("18:30", cell(2900, [""])),
  row("19:00", cell(2900, ["Watch", "19:00–20:30"], '<w:vMerge w:val="restart"/>')),
  row("19:30", cell(2900, [""], "<w:vMerge/>")),
  row("20:00", cell(2900, [""], "<w:vMerge/>")),
].join("")}</w:tbl><w:p/>`;

/** True when the line is the row whose first cell holds `time`, its look in a span or not. */
const timeIn = (l: string, time: string): boolean => (l.split("|")[1] ?? "").includes(time);

/** The first room of the row at `time` written as `words`. */
const roomAt =
  (time: string, words: string) =>
  (lines: string[]): string[] =>
    lines.map((l) => {
      if (!timeIn(l, time)) return l;
      const places = l.split("|");
      places[2] = ` ${words} `;
      return places.join("|");
    });

const lineOf = (file: string, words: string): number =>
  bodyLines(file).findIndex((l) => l.includes(words)) + 1;
const rowAt = (file: string, time: string): number =>
  bodyLines(file).findIndex((l) => timeIn(l, time)) + 1;

describe("a timetable whose font sits on its words' runs", () => {
  it("sets a word typed into an empty cell in the font and size of the cells around it, and says so", async () => {
    const file = wordFile("Timetable.docx", TIMETABLE);
    await runAo(["open", file], {});
    expect(bodyLines(file).find((l) => l.includes("⟦table"))).toMatch(/Arial 7\.5 pt\] ⟦table/u);
    editBody(file, roomAt("18:30", "Chess club"));
    const saved = await runAo(["save", file], {});
    expect(saved.exit, saved.text).toBe(0);
    expect(saved.text).toContain('"Chess club" made Arial, 7.5 pt, as the cells around it');
    const typed =
      [...mainXml(file).matchAll(/<w:r>(?:(?!<\/w:r>)[\s\S])*<\/w:r>/gu)]
        .map((m) => m[0])
        .find((r) => r.includes(">Chess club</w:t>")) ?? "";
    expect(typed).toContain('w:ascii="Arial"');
    expect(typed).toContain('<w:sz w:val="15"/>');
  });
});

describe("a row of an exact height", () => {
  it("names a cell whose two lines need more than its one row gives, and not the merged block that holds its own", async () => {
    const file = wordFile("Timetable.docx", TIMETABLE);
    await runAo(["open", file], {});
    editBody(file, roomAt("18:30", "Chess club ¶ 18:30–21:00"));
    const saved = await runAo(["save", file], {});
    expect(saved.exit).toBe(0);
    const at = rowAt(file, "18:30");
    expect(saved.text).toContain(HEAD);
    // Two lines of Arial 7.5 pt in a row Word draws at 16.5 pt: the second is cut.
    expect(saved.text).toMatch(
      new RegExp(`body\\.md line ${at}: cell 2 needs 2 lines[^\\n]*16\\.5 pt[^\\n]*cuts off`, "u"),
    );
    expect(saved.text).not.toMatch(/cell 3 needs/u);
  });

  it("names a cut cell again when a save rewrites its words, and not when a save writes another row", async () => {
    const file = wordFile("Timetable.docx", TIMETABLE);
    await runAo(["open", file], {});
    editBody(file, roomAt("18:30", "Chess club ¶ 18:30–21:00"));
    expect((await runAo(["save", file], {})).text).toContain(HEAD);
    editBody(file, roomAt("18:30", "Chess club ¶ not 1st Wednesday"));
    const rewritten = await runAo(["save", file], {});
    expect(rewritten.text).toMatch(
      new RegExp(`line ${rowAt(file, "18:30")}: cell 2 needs 2 lines`, "u"),
    );
    editBody(file, roomAt("20:00", "Tidy up"));
    const other = await runAo(["save", file], {});
    expect(other.exit).toBe(0);
    expect(other.text).not.toContain(HEAD);
  });

  it("says a cell cut before the save, whose words the save rewrites, was cut before, not made by the save", async () => {
    const file = wordFile(
      "Timetable.docx",
      TIMETABLE.replace(
        `${cell(900, ["18:30"])}${cell(2900, [""])}`,
        `${cell(900, ["18:30"])}${cell(2900, ["Chess club", "18:30–21:00"])}`,
      ),
    );
    await runAo(["open", file], {});
    editBody(file, (lines) => lines.map((l) => l.replace("Chess club", "Chess society")));
    const saved = await runAo(["save", file], {});
    expect(saved.exit).toBe(0);
    expect(saved.text).not.toContain(HEAD);
    expect(saved.text).toContain("Word will still draw these wrong, as it did before this save:");
    expect(saved.text).toMatch(
      new RegExp(`body\\.md line ${rowAt(file, "18:30")}: cell 2 needs 2 lines`, "u"),
    );
  });

  it("names nothing for a one-line cell whose space after runs past its row: the space is below its words", async () => {
    // Arial 11 pt at Word's line 1.08 and 8 pt after: the line is 11 x 1.15 x 1.08, under 14 pt, in a 20 pt row.
    const spaced = (text: string): string =>
      `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr><w:p><w:pPr><w:spacing w:after="160" w:line="259" w:lineRule="auto"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:sz w:val="22"/></w:rPr><w:t xml:space="preserve">${text}</w:t></w:r></w:p></w:tc>`;
    const form = `<w:tbl><w:tblPr><w:tblW w:w="6000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>${[
      ["Room A", "Monday"],
      ["Room C", "Tuesday"],
    ]
      .map(
        ([a, b]) =>
          `<w:tr><w:trPr><w:trHeight w:val="400" w:hRule="exact"/></w:trPr>${spaced(a ?? "")}${spaced(b ?? "")}</w:tr>`,
      )
      .join("")}</w:tbl><w:p/>`;
    const file = wordFile("Form.docx", form);
    await runAo(["open", file], {});
    editBody(file, (lines) => lines.map((l) => l.replace("Room A", "Room B")));
    const saved = await runAo(["save", file], {});
    expect(saved.exit).toBe(0);
    expect(saved.text).toContain('"Room A" → "Room B"');
    expect(saved.text).not.toContain("Word will");
  });

  it("names nothing for a cell whose one line fits its row", async () => {
    const file = wordFile("Timetable.docx", TIMETABLE);
    await runAo(["open", file], {});
    editBody(file, roomAt("18:30", "Chess club"));
    const saved = await runAo(["save", file], {});
    expect(saved.exit).toBe(0);
    expect(saved.text).not.toContain(HEAD);
  });
});

const body = (text: string): string =>
  `<w:p><w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;
/** A file whose Heading 1 keeps no line with the next, as some tools write their headings. */
const unkept = (file: string): void =>
  editStyles(file, (xml) =>
    xml.replace(/(<w:style [^>]*w:styleId="Heading1"[\s\S]*?)<w:keepNext\/>/u, "$1"),
  );

describe("a heading a break leaves alone at a page's foot", () => {
  it("names nothing for a heading in a style not kept with the next line where no break follows it", async () => {
    const file = wordFile(
      "Handbook.docx",
      `${body("Welcome to the pantry.")}${body("Bring gloves.")}`,
    );
    unkept(file);
    await runAo(["open", file], {});
    editBody(file, inserted("Welcome to the pantry.", "[Heading 1] Food safety"));
    const saved = await runAo(["save", file], {});
    expect(saved.exit).toBe(0);
    // Where the page ends decides whether Word leaves it alone, and the file alone does not say.
    expect(saved.text).not.toContain(HEAD);
    expect(saved.text).not.toContain("keep with next");
  });

  it("names nothing for a heading whose style keeps it with the next line", async () => {
    const file = wordFile(
      "Handbook.docx",
      `${body("Welcome to the pantry.")}${body("Bring gloves.")}`,
    );
    await runAo(["open", file], {});
    editBody(file, inserted("Welcome to the pantry.", "[Heading 1] Food safety"));
    const saved = await runAo(["save", file], {});
    expect(saved.exit).toBe(0);
    expect(saved.text).not.toContain(HEAD);
  });

  it("names a heading a save writes just before a page break", async () => {
    const file = wordFile(
      "Handbook.docx",
      `${body("Welcome to the pantry.")}<w:p><w:r><w:br w:type="page"/></w:r></w:p>${body("Bring gloves.")}`,
    );
    await runAo(["open", file], {});
    editBody(file, inserted("Welcome to the pantry.", "[Heading 1] Food safety"));
    const saved = await runAo(["save", file], {});
    expect(saved.exit).toBe(0);
    const at = lineOf(file, "Food safety");
    expect(saved.text).toMatch(new RegExp(`body\\.md line ${at}: [^\\n]*starts a new page`, "u"));
  });
});
