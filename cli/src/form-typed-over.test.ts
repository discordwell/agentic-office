// Words typed in body.md where a line shows a form field, the field's token gone, go into the field as they do when a
// person types there in Word: a text field, a list, a date, an older field, a field round a table cell, and a tick.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, removeCopies, reopenedLines } from "./testing/files.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const run = (text: string): string => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
const para = (...parts: string[]): string => `<w:p>${parts.join("")}</w:p>`;
let id = 70;
/** A content control of this kind that shows `prompt`. */
const control = (name: string, kind: string, prompt: string): string =>
  `<w:sdt><w:sdtPr><w:alias w:val="${name}"/><w:tag w:val="${name}"/><w:id w:val="${++id}"/><w:showingPlcHdr/>${kind}</w:sdtPr><w:sdtContent><w:r><w:rPr><w:rStyle w:val="PlaceholderText"/></w:rPr><w:t>${prompt}</w:t></w:r></w:sdtContent></w:sdt>`;
const LIST =
  '<w:dropDownList><w:listItem w:displayText="Rowing boat" w:value="row"/><w:listItem w:displayText="Sailing boat" w:value="sail"/><w:listItem w:displayText="Canoe" w:value="canoe"/></w:dropDownList>';
const DAY =
  '<w:date><w:dateFormat w:val="d MMMM yyyy"/><w:lid w:val="en-GB"/><w:storeMappedDataAs w:val="dateTime"/><w:calendar w:val="gregorian"/></w:date>';
const BOX =
  '<w:sdt><w:sdtPr><w:id w:val="70"/><w14:checkbox><w14:checked w14:val="0"/><w14:checkedState w14:val="2612" w14:font="MS Gothic"/><w14:uncheckedState w14:val="2610" w14:font="MS Gothic"/></w14:checkbox></w:sdtPr><w:sdtContent><w:r><w:t>☐</w:t></w:r></w:sdtContent></w:sdt>';
const mark = (type: string, data = ""): string => `<w:r><w:fldChar w:fldCharType="${type}">${data}</w:fldChar></w:r>`;
/** An older text field, empty as Word makes one (ECMA-376 17.16.17). */
const OLDER = `${mark("begin", '<w:ffData><w:name w:val="Club"/><w:enabled/><w:calcOnExit w:val="0"/><w:textInput/></w:ffData>')}<w:r><w:instrText xml:space="preserve"> FORMTEXT </w:instrText></w:r>${mark("separate")}${run("\u2002".repeat(5))}${mark("end")}`;
const cell = (content: string): string =>
  `<w:tc><w:tcPr><w:tcW w:w="4500" w:type="dxa"/></w:tcPr>${content}</w:tc>`;
const row = (...cells: string[]): string =>
  `<w:tbl><w:tblPr><w:tblW w:w="9000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="4500"/><w:gridCol w:w="4500"/></w:tblGrid><w:tr>${cells.join("")}</w:tr></w:tbl>`;

const shown = (words: string): string => `⟦control "${words}"⟧`;

/** The file opened, its body edited and saved: what the save said. */
async function saved(
  file: string,
  edits: readonly ((lines: string[]) => string[])[],
): Promise<{ readonly exit: number; readonly text: string }> {
  await runAo(["open", file], {});
  for (const e of edits) editBody(file, e);
  return await runAo(["save", file], {});
}

describe("words typed where a form field stood", () => {
  const form = (): string =>
    wordFile(
      "Berth.docx",
      para(run("Skipper: "), control("skipper", "<w:text/>", "Your full name")) +
        para(run("Kind: "), control("kind", LIST, "Choose an item."), run(" of boat")) +
        para(run("Club: "), OLDER) +
        row(cell(para(run("Arrives"))), cell(para(control("day", DAY, "Pick the day")))) +
        para(BOX, run(" The boat is insured.")),
    );
  const over = (on: string, words: string) => (lines: string[]): string[] =>
    lines.map((l) => (l.includes(on) ? l.replace(/⟦(?:control|field|check box)[^⟧]*⟧/u, () => words) : l));

  it("go into it, a tick into its box, and the form keeps every field", async () => {
    const file = form();
    const r = await saved(file, [
      over("Skipper", "Ines Moura"),
      over("Kind", "Canoe"),
      over("Club", "Avon SC"),
      over("Arrives", "3 May 2027"),
      over("insured", "☒"),
    ]);
    expect(r.text).not.toMatch(/Not written|Not saved|deleted/u);
    expect(r.text).toContain('form field filled: "Ines Moura"');
    const again = (await reopenedLines(file)).join("\n");
    expect(again).toContain(`Skipper: ${shown("Ines Moura")}`);
    expect(again).toContain(`Kind: ${shown("Canoe")} of boat`);
    expect(again).toContain('Club: ⟦field FORMTEXT: "Avon SC"⟧');
    expect(again).toContain(`| ${shown("3 May 2027")} |`);
    expect(again).toContain("⟦check box ☒⟧ The boat is insured.");
  });

  it("are held to what it takes", async () => {
    const file = form();
    const r = await saved(file, [over("Kind", "Barge")]);
    expect(r.exit).toBe(1);
    expect(r.text).toContain('"Rowing boat", "Sailing boat", "Canoe"');
    expect(mainXml(file)).not.toContain("Barge");
  });

  it("take its place where they are its own words, or where its token stands on another line now", async () => {
    const file = form();
    await saved(file, [over("Skipper", "Ines Moura")]);
    const plain = await saved(file, [over("Skipper", "Ines Moura")]);
    expect(plain.exit).toBe(0);
    expect((await reopenedLines(file)).join("\n")).toMatch(/Skipper: Ines Moura$/mu);
    const moved = await saved(file, [
      over("Kind", "see below"),
      (lines) => lines.flatMap((l) => (l.includes("Club: ") ? [l, `Boat: ${shown("Choose an item.")}`] : [l])),
    ]);
    expect(moved.text).not.toMatch(/Not written|Not saved/u);
    const again = (await reopenedLines(file)).join("\n");
    expect(again).toContain("Kind: see below of boat");
    expect(again).toContain(`Boat: ${shown("Choose an item.")}`);
  });
});
