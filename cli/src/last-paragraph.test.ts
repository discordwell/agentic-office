// A container's last paragraph taken out while a paragraph before it stays goes whole when changes are written
// directly. It is not emptied and kept with its own look, as a container's only paragraph is, so no empty cell
// paragraph or bulleted empty item is left.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, reopenedLines, removeCopies } from "./testing/files.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const run = (t: string): string => `<w:r><w:t xml:space="preserve">${t}</w:t></w:r>`;
const para = (t: string): string => `<w:p>${run(t)}</w:p>`;
const indented = (t: string): string => `<w:p><w:pPr><w:ind w:left="1440"/></w:pPr>${run(t)}</w:p>`;
const cell = (...ps: string[]): string => `<w:tc>${ps.join("")}</w:tc>`;
const BODY = `<w:tbl><w:tblPr><w:tblW w:w="6000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="4000"/></w:tblGrid><w:tr>${cell(para("Start"))}${cell(para("On signature"), indented("[Fill in another date]"))}</w:tr></w:tbl>${para("Signed below.")}${indented("[Add a note]")}`;

/** Each paragraph's words, in order, cells' among them. */
const words = (file: string): string[] =>
  [...mainXml(file).matchAll(/<w:p\b[\s\S]*?<\/w:p>/gu)].map((m) =>
    [...m[0].matchAll(/<w:t[^>]*>([^<]*)<\/w:t>/gu)].map((t) => t[1]).join(""),
  );

describe("a last paragraph taken out with a paragraph before it that stays", () => {
  it("goes whole, in a cell and at the body's end, when changes are written directly", async () => {
    const file = wordFile("Order.docx", BODY);
    await runAo(["open", file], {});
    editBody(file, (ls) =>
      ls
        .filter((l) => !l.includes("[Add a note]"))
        .map((l) => l.replace(/ ¶ \{[0-9a-z]{6}\}[^|]*\[Fill in another date\] \|$/u, " |")),
    );
    const saved = await runAo(["save", file], {});
    expect({ exit: saved.exit, text: saved.text }).toMatchObject({ exit: 0 });
    expect(saved.text).not.toContain("emptied");
    expect(words(file)).toEqual(["Start", "On signature", "Signed below."]);
    expect(
      (await reopenedLines(file)).filter((l) => /^\{[0-9a-z]{6}\}( \[[^\]]*\])?$/u.test(l)),
    ).toEqual([]);
  });

  // A cell's last two paragraphs taken out: the last goes too, not emptied.
  it("goes whole with the paragraphs taken out just before it", async () => {
    const two = `${cell(para("Start"))}${cell(para("On signature"), indented("[Fill in another date]"), indented("[Or this one]"))}`;
    const file = wordFile("Order.docx", BODY.replace(/<w:tr>.*<\/w:tr>/u, `<w:tr>${two}</w:tr>`));
    await runAo(["open", file], {});
    editBody(file, (ls) =>
      ls.map((l) =>
        l.includes("On signature") ? l.replace(/ ¶ \{[0-9a-z]{6}\}[^|]*\|$/u, " |") : l,
      ),
    );
    const saved = await runAo(["save", file], {});
    expect({ exit: saved.exit, text: saved.text }).toMatchObject({ exit: 0 });
    expect(saved.text).not.toContain("emptied");
    expect(words(file)).toEqual(["Start", "On signature", "Signed below.", "[Add a note]"]);
  });
});
