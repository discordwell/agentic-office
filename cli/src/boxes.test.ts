// Check boxes: Word reads a box's state, not the glyph it shows, so the folder shows each box as ticked or not, a tick
// is one character written, and the save sets the state. A content control's box (inline, and one at block level
// around its paragraph) and an old form field's box alike.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies, reopenedLines } from "./testing/files.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const box = (checked: boolean): string =>
  `<w:sdtPr><w:id w:val="7"/><w14:checkbox><w14:checked w14:val="${checked ? 1 : 0}"/><w14:checkedState w14:val="2612" w14:font="MS Gothic"/><w14:uncheckedState w14:val="2610" w14:font="MS Gothic"/></w14:checkbox></w:sdtPr>`;
const glyph = (checked: boolean): string =>
  `<w:r><w:rPr><w:rFonts w:ascii="MS Gothic" w:hAnsi="MS Gothic"/></w:rPr><w:t>${checked ? "☒" : "☐"}</w:t></w:r>`;
const words = (text: string): string => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
const formBox = (checked: boolean): string =>
  `<w:r><w:fldChar w:fldCharType="begin"><w:ffData><w:name w:val="Check1"/><w:enabled/><w:calcOnExit w:val="0"/><w:checkBox><w:sizeAuto/><w:default w:val="${checked ? 1 : 0}"/></w:checkBox></w:ffData></w:fldChar></w:r><w:r><w:instrText xml:space="preserve"> FORMCHECKBOX </w:instrText></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>`;

/** A form with an inline control box, a block-level control box around its paragraph, and an old form field box. */
const form = (checked: boolean): string =>
  wordFile(
    "Grant form.docx",
    [
      `<w:p>${words("I agree to the terms ")}<w:sdt>${box(checked)}<w:sdtContent>${glyph(checked)}</w:sdtContent></w:sdt></w:p>`,
      `<w:p>${words("The company is owned in the EU:")}</w:p>`,
      `<w:sdt>${box(checked)}<w:sdtContent><w:p>${glyph(checked)}</w:p></w:sdtContent></w:sdt>`,
      `<w:p>${words("Send it by post ")}${formBox(checked)}</w:p>`,
    ].join(""),
  );

const shown = (checked: boolean): string => `⟦check box ${checked ? "☒" : "☐"}⟧`;
const boxesIn = (lines: readonly string[], checked: boolean): number =>
  lines.join("\n").split(shown(checked)).length - 1;

describe("check boxes", () => {
  it("shows each box's state, and writing ☒ in it ticks the box itself, the glyph following", async () => {
    const file = form(false);
    expect((await runAo(["open", file], {})).exit).toBe(0);
    expect(boxesIn(bodyLines(file), false)).toBe(3);
    editBody(file, (lines) => lines.map((l) => l.replaceAll(shown(false), shown(true))));
    const saved = await runAo(["save", file], {});
    expect(saved.text).not.toMatch(/Not written|Not saved/u);
    expect(saved.exit).toBe(0);
    const xml = mainXml(file);
    expect(xml.split('w14:checked w14:val="1"').length - 1).toBe(2);
    expect(xml.split("<w:t>☒</w:t>").length - 1).toBe(2);
    expect(xml).toContain('<w:checked w:val="1"/>');
    expect(xml).toContain("FORMCHECKBOX");
    expect(boxesIn(await reopenedLines(file), true)).toBe(3);
  });

  it("writing ☐ in a ticked box clears it", async () => {
    const file = form(true);
    await runAo(["open", file], {});
    expect(boxesIn(bodyLines(file), true)).toBe(3);
    editBody(file, (lines) => lines.map((l) => l.replaceAll(shown(true), shown(false))));
    expect((await runAo(["save", file], {})).exit).toBe(0);
    const xml = mainXml(file);
    expect(xml.split('w14:checked w14:val="0"').length - 1).toBe(2);
    expect(xml).toContain('<w:checked w:val="0"/>');
    expect(boxesIn(await reopenedLines(file), false)).toBe(3);
  });
});
