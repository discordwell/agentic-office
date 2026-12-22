// What a save left untrue in the lines it did not change: the date it moved in the text and not in a footnote, the
// name it changed and a picture's alt text still says, the figure of a table a sentence still quotes, the total its
// rows no longer add up to. Each is named with its words and what to write; where the save left nothing, or where the
// same value may speak of another thing, the receipt says nothing.
import { mkdtempSync, rmSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, removeCopies } from "./testing/files.ts";
import { wordFile, wordFileWithNotes } from "./testing/word.ts";

afterEach(removeCopies);

const run = (text: string): string => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
const para = (text: string): string => `<w:p>${run(text)}</w:p>`;
const noted = (text: string, note: number): string =>
  `<w:p>${run(text)}<w:r><w:footnoteReference w:id="${note}"/></w:r></w:p>`;
const table = (...rows: readonly string[]): string => {
  const cells = (row: string): string[] => row.split("|").map((c) => c.trim());
  const grid = cells(rows[0] ?? "").map(() => '<w:gridCol w:w="2400"/>');
  return `<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid>${grid.join("")}</w:tblGrid>${rows
    .map((r) => `<w:tr>${cells(r).map((c) => `<w:tc><w:tcPr><w:tcW w:w="2400" w:type="dxa"/></w:tcPr>${para(c)}</w:tc>`).join("")}</w:tr>`)
    .join("")}</w:tbl>`;
};
const picture = (alt: string): string =>
  `<w:p><w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="457200" cy="457200"/><wp:docPr id="1" name="Picture 1" descr="${alt}"/><a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"/></a:graphic></wp:inline></w:drawing></w:r></w:p>`;

/** Puts `to` for each `from` on the body's lines that hold `on`. */
const put = (from: string, to: string, on = "") => (lines: string[]): string[] =>
  lines.map((l) => (l.includes(on) ? l.replaceAll(from, to) : l));

type Edit = (lines: string[]) => string[];

async function open(file: string): Promise<void> {
  const opened = await runAo(["open", file], {});
  expect(opened.exit, opened.text).toBe(0);
}

/** The receipt's lines on what the work so far left untrue, after a save of `edits` to the body. */
async function next(file: string, ...edits: Edit[]): Promise<string[]> {
  for (const edit of edits) editBody(file, edit);
  const saved = await runAo(["save", file], {});
  expect(saved.exit, saved.text).toBe(0);
  expect(saved.text).toContain("Proven unchanged");
  return saved.text.split("\n").filter((l) => /still stands in|was the sum of|left untrue/u.test(l));
}

async function left(file: string, ...edits: Edit[]): Promise<string[]> {
  await open(file);
  return next(file, ...edits);
}

describe("a value a save changed in some places and left in others", () => {
  it("names the footnote that still gives the old date, with its words and the new date", async () => {
    const file = wordFileWithNotes(
      "Peat survey.docx",
      [
        para("Samples close on 14 May 2032."),
        noted("The yard takes no sample after 14 May 2032", 1),
        para("The results follow in June."),
      ].join(""),
      ["Bring them to the gate, until 3 pm on 14 May 2032."],
    );
    expect(await left(file, put("14 May 2032", "28 May 2032"))).toEqual([
      '"14 May 2032", changed to "28 May 2032" in 2 places, still stands in notes.md line 1 ("Bring them to the gate, until 3 pm on 14 May 2032."). Write "28 May 2032" there, unless it means another date.',
    ]);
  });

  it("knows the date in its other forms, and gives the new one in each", async () => {
    const file = wordFile(
      "Peat survey.docx",
      [
        para("Samples close on 14 May 2032."),
        para("The yard takes no sample after 14 May 2032."),
        para("The gate shuts on the afternoon of the 14th of May."),
        table("Step | Day", "Samples close | 14/05/2032", "Results out | 11/06/2032"),
      ].join(""),
    );
    expect(await left(file, put("14 May 2032", "28 May 2032"))).toEqual([
      '"14 May 2032", changed to "28 May 2032" in 2 places, still stands in body.md line 3 ("The gate shuts on the afternoon of the 14th of May.") and body.md line 6 ("Samples close | 14/05/2032"). Write "28th of May" and "28/05/2032" there, unless it means another date.',
    ]);
  });

  it("names a picture's alt text no line of the folder holds, and what to do about it", async () => {
    const file = wordFile(
      "Yard rules.docx",
      [
        para("Ask Ulvar Brisk for the key."),
        para("Ulvar Brisk signs the book each night."),
        picture("The gate, with Ulvar Brisk beside it"),
      ].join(""),
    );
    expect(await left(file, put("Ulvar Brisk", "Ysolt Fenn"))).toEqual([
      `"Ulvar Brisk", changed to "Ysolt Fenn" in 2 places, still stands in a picture's alt text (word/document.xml) ("The gate, with Ulvar Brisk beside it"). No line of the folder holds it: change it in the saved file's XML, or say in your reply that it stays.`,
    ]);
  });

  it("names the title of the file once, by the line that writes it", async () => {
    const file = wordFile(
      "Peat survey.docx",
      [para("Samples close on 14 May 2032."), para("The yard takes no sample after 14 May 2032.")].join(""),
      undefined,
      "Peat survey, closing 14/05/2032",
    );
    const [line, ...more] = await left(file, put("14 May 2032", "28 May 2032"));
    expect(more).toEqual([]);
    expect(line).toMatch(
      /^"14 May 2032", changed to "28 May 2032" in 2 places, still stands in the file's title \(styles\.md line \d+\) \("Peat survey, closing 14\/05\/2032"\)\. Write "28\/05\/2032" there, unless it means another date\.$/u,
    );
  });

  it("names the footer when the one line that dates the document moved", async () => {
    const file = wordFile(
      "Yard rules.docx",
      [para("Issued: 2 March 2032"), para("Ring the bell twice.")].join(""),
      para("Yard rules, 2 March 2032"),
    );
    expect(await left(file, put("2 March 2032", "6 May 2032"))).toEqual([
      '"2 March 2032", changed to "6 May 2032" in body.md line 1, still stands in header-footer.md line 1 ("Yard rules, 2 March 2032"). Write "6 May 2032" there, unless it means another date.',
    ]);
  });

  it("asks which of the two is right when a sentence no longer quotes the table", async () => {
    const file = wordFile(
      "Yard use.docx",
      [
        para("The kiln burned 1,742 loads, more than the two sheds together."),
        table("Place | Loads", "Kiln | 1,742", "Sheds | 905"),
      ].join(""),
    );
    expect(await left(file, put("1,742", "1,760", "together"))).toEqual([
      '"1,742", changed to "1,760" in body.md line 1, still stands in body.md line 4 ("Kiln | 1,742"). Make the two agree: "1,760" there, or "1,742" again in the other.',
    ]);
  });

  it("names the sentence that still quotes a figure of a table the save changed", async () => {
    const file = wordFile(
      "Yard use.docx",
      [
        para("The kiln burned 1,742 loads, more than the two sheds together."),
        table("Place | Loads", "Kiln | 1,742", "Sheds | 905"),
      ].join(""),
    );
    expect(await left(file, put("1,742", "1,760", "Kiln |"))).toEqual([
      '"1,742", changed to "1,760" in body.md line 4, still stands in body.md line 1 ("The kiln burned 1,742 loads, more than the two…"). Write "1,760" there, unless it means another figure.',
    ]);
  });

  it("names a total that its rows gave before the save and no longer give", async () => {
    const file = wordFile(
      "Yard costs.docx",
      table("Item | Loads | Cost", "Clay | 3 | £310.50", "Lime | 1 | £120.00", "Carriage | | £45.00", "Total | | £475.50"),
    );
    expect(await left(file, put("£120.00", "£150.00"))).toEqual([
      '"£475.50" in body.md line 6 ("Total | £475.50") was the sum of the rows from body.md line 3 to body.md line 5 and no longer is: they add up to £505.50. Write "£505.50" there, or put right the row that is wrong.',
    ]);
  });
});

describe("the saves of one piece of work", () => {
  const plan = (): string =>
    wordFile(
      "Peat survey.docx",
      [
        para("Samples close on 14 May 2032."),
        para("The yard takes no sample after 14 May 2032."),
        para("A sample brought after 14 May 2032 goes back."),
        para("Lock the gate at noon on 14 May 2032."),
        para("Bring a spade."),
      ].join(""),
    );

  it("name a place left by the save before, once, for as long as something changed there", async () => {
    const file = plan();
    await open(file);
    const [was, now] = ["14 May 2032", "28 May 2032"];
    expect(await next(file, put(was, now, "close"), put(was, now, "takes"))).toEqual([
      expect.stringContaining('still stands in body.md line 3 ("A sample brought after 14 May 2032 goes back.") and body.md line 4'),
    ]);
    // Of the two places one is put right: the other alone is named, though this save changed the date in one place.
    expect(await next(file, put(was, now, "brought"))).toEqual([
      '"14 May 2032", changed to "28 May 2032" in 3 places, still stands in body.md line 4 ("Lock the gate at noon on 14 May 2032."). Write "28 May 2032" there, unless it means another date.',
    ]);
    // It is left on purpose: a receipt that said so does not say it again.
    expect(await next(file, put("a spade", "two spades"))).toEqual([]);
  });

  it("hand over what still stands once more before the turn ends, and nothing once it is put right", async () => {
    const data = mkdtempSync(join(tmpdir(), "ao-left-"));
    const env = { PATH: "", CLAUDE_CODE_SESSION_ID: "peat", AO_DATA: data };
    const pending = async (): Promise<string[]> =>
      (await runAo(["pending", "--session", "peat"], env)).text.split("\n").filter((l) => l.startsWith("- body.md"));
    try {
      const file = plan();
      await runAo(["open", file], env);
      editBody(file, put("14 May 2032", "28 May 2032", "takes"));
      editBody(file, put("14 May 2032", "28 May 2032", "close"));
      editBody(file, put("14 May 2032", "28 May 2032", "Lock"));
      await runAo(["save", file], env);
      expect(await pending()).toEqual([
        '- body.md line 3 ("A sample brought after 14 May 2032 goes back."): it still says "14 May 2032", where 3 places now say "28 May 2032". Write "28 May 2032" there, unless it means another date.',
      ]);
      expect(await pending()).toEqual([]);
      editBody(file, put("a spade", "two spades"));
      editBody(file, put("14 May 2032", "28 May 2032", "brought"));
      await runAo(["save", file], env);
      expect(await pending()).toEqual([]);
    } finally {
      rmSync(data, { recursive: true, force: true });
    }
  });

  it("start anew after an undo", async () => {
    const file = plan();
    await open(file);
    await next(file, put("14 May 2032", "28 May 2032", "close"), put("14 May 2032", "28 May 2032", "takes"));
    const undone = await runAo(["undo", file], {});
    expect(undone.exit, undone.text).toBe(0);
    expect(await next(file, put("a spade", "two spades"))).toEqual([]);
  });
});

describe("a save that leaves nothing untrue", () => {
  it("says nothing when it changed every place", async () => {
    const file = wordFileWithNotes(
      "Peat survey.docx",
      [para("Samples close on 14 May 2032."), noted("None is taken after 14 May 2032", 1)].join(""),
      ["The gate shuts at 3 pm."],
    );
    expect(await left(file, put("14 May 2032", "28 May 2032"))).toEqual([]);
  });

  it("says nothing of another row or another labelled line with the same value", async () => {
    const file = wordFile(
      "Yard plan.docx",
      [
        table("Step | Day | Cost", "Fence | 14 May 2032 | £400.00", "Drain | 14 May 2032 | £400.00"),
        para("Paint: 14 May 2032"),
      ].join(""),
    );
    expect(
      await left(file, put("14 May 2032", "28 May 2032", "Fence"), put("£400.00", "£450.00", "Fence")),
    ).toEqual([]);
  });

  it("says nothing of a line that tells what was so before, or that gives both", async () => {
    const file = wordFile(
      "Peat survey.docx",
      [
        para("Samples close on 14 May 2032."),
        para("The yard takes no sample after 14 May 2032."),
        para("The first call, of 2 March, gave the original date of 14 May 2032."),
      ].join(""),
    );
    expect(
      await left(file, put("14 May 2032", "28 May 2032", "close"), put("14 May 2032", "28 May 2032 (it was 14 May 2032)", "takes")),
    ).toEqual([]);
  });

  it("says nothing of the earlier rows of a record of versions", async () => {
    const file = wordFile(
      "Yard rules.docx",
      [
        para("Yard rules, in force from 14 May 2032."),
        para("Every gate has a new lock from 14 May 2032."),
        table("Version | Date | Change", "1.0 | 14 May 2032 | First issue", "0.9 | 2 March 2032 | Draft"),
      ].join(""),
    );
    expect(
      await left(file, put("14 May 2032", "28 May 2032", "in force"), put("14 May 2032", "28 May 2032", "Every")),
    ).toEqual([]);
  });

  it("says nothing of a header with the day of another line", async () => {
    const file = wordFile(
      "Yard rules.docx",
      [para("Next bell test: 2 March 2032"), para("Ring the bell twice.")].join(""),
      para("Yard rules, 2 March 2032"),
    );
    expect(await left(file, put("2 March 2032", "6 May 2032"))).toEqual([]);
  });

  it("says nothing of a figure two sentences have for two things", async () => {
    const file = wordFile(
      "Yard use.docx",
      [para("The kiln burned 640 loads in May."), para("A ladder of 640 cm hangs by the door.")].join(""),
    );
    expect(await left(file, put("640 loads", "655 loads"))).toEqual([]);
  });
});
