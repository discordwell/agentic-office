// The look new text takes: a new row's cells copy the row beside it cell by cell, as
// Word's Insert Row does (paragraph properties, the text's face and size, its direction); the first words typed into
// an empty cell take the look its paragraph mark carries, as Word types them; a new line with a tab lines up with
// the nearest tabbed line of its style. A new row's text takes its row's bold too.
import type { DocState } from "@agentic-office/contracts";
import { describe, expect, test } from "vitest";
import { mainXml, open } from "./ops.fixture.ts";
import { blocksOf, grid, rowsOf, tbl, write } from "./tables.fixture.ts";

const RIGHT = '<w:jc w:val="right"/>';
const ARIAL = '<w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:sz w:val="16"/>';
/** A cell whose paragraph has `pPr` and whose text run has `rPr`; empty text: a run-less paragraph with that mark. */
const cell = (text: string, pPr: string, rPr: string): string =>
  text === ""
    ? `<w:tc><w:p><w:pPr>${pPr}<w:rPr>${rPr}</w:rPr></w:pPr></w:p></w:tc>`
    : `<w:tc><w:p><w:pPr>${pPr}<w:rPr>${rPr}</w:rPr></w:pPr><w:r><w:rPr>${rPr}</w:rPr><w:t>${text}</w:t></w:r></w:p></w:tc>`;
const row = (cells: readonly string[]): string => `<w:tr>${cells.join("")}</w:tr>`;

const appropriations = (): DocState =>
  open({
    body: tbl(
      [
        row([cell("Item", "", ""), cell("2018", RIGHT, ARIAL)]),
        row([cell("Ordinary", "", ARIAL), cell("120", RIGHT, `<w:b/>${ARIAL}`)]),
      ],
      [3000, 2000],
    ),
  });

/** Each paragraph of the new row's cells as written: its pPr children and the run properties of its text. */
function newCells(xml: string, words: readonly string[]): { pPr: string; rPr: string }[] {
  return words.map((w) => {
    const at = xml.indexOf(`>${w}</w:t>`);
    const p = xml.lastIndexOf("<w:p>", at);
    const para = xml.slice(p, at);
    const pPr = /<w:pPr>(.*?)<w:rPr>/u.exec(para)?.[1] ?? "";
    const rPr = [...para.matchAll(/<w:r><w:rPr>(.*?)<\/w:rPr>/gu)].at(-1)?.[1] ?? "";
    return { pPr, rPr };
  });
}

describe.each(["tracked", "direct"] as const)("new text in a table, %s", (mode) => {
  test("a new row's cells take the paragraph look and the text look of the row they copy, cell by cell", () => {
    const base = appropriations();
    const anchor = rowsOf(base)[1]?.anchor;
    if (anchor === undefined) throw new Error("no row");
    const out = write(
      base,
      [{ op: "insert_blocks", where: "after", anchor, blocks: [{ cells: ["Special", "118"] }] }],
      mode,
    );
    expect(grid(out.next).at(-1)).toEqual(["Special", "118"]);
    expect(newCells(mainXml(out.next), ["Special", "118"])).toEqual([
      { pPr: "", rPr: ARIAL },
      { pPr: RIGHT, rPr: ARIAL.replace("<w:sz", "<w:b/><w:sz") },
    ]);
  });

  // A right-to-left index whose entries each link to a form.
  test("a new row's words do not take the link style of the words they copy", () => {
    const link = `<w:hyperlink w:anchor="form9"><w:r><w:rPr><w:rStyle w:val="Hyperlink"/>${ARIAL}</w:rPr><w:t>Form 9</w:t></w:r></w:hyperlink>`;
    const linked = `<w:tc><w:p><w:pPr><w:rPr>${ARIAL}</w:rPr></w:pPr>${link}</w:p></w:tc>`;
    const base = open({ body: tbl([row([cell("9", "", ARIAL), linked])], [1000, 4000]) });
    const anchor = rowsOf(base)[0]?.anchor;
    if (anchor === undefined) throw new Error("no row");
    const out = write(
      base,
      [{ op: "insert_blocks", where: "after", anchor, blocks: [{ cells: ["19", "Discharge"] }] }],
      mode,
    );
    expect(newCells(mainXml(out.next), ["Discharge"])).toEqual([{ pPr: "", rPr: ARIAL }]);
  });

  test("a new line that holds a tab takes the tab stops of the nearest tabbed line of its style, and its tabs' look", () => {
    const stops = '<w:tabs><w:tab w:val="left" w:pos="7200"/></w:tabs>';
    const blank = '<w:r><w:rPr><w:rStyle w:val="FormLine"/></w:rPr><w:tab/></w:r>';
    const base = open({
      body: `<w:p><w:r><w:t>Before.</w:t></w:r></w:p><w:p><w:pPr>${stops}</w:pPr><w:r><w:t>Name:</w:t></w:r>${blank}</w:p>`,
    });
    const anchor = blocksOf(base)[1]?.anchor;
    if (anchor === undefined) throw new Error("no line");
    const out = write(
      base,
      [{ op: "insert_blocks", where: "after", anchor, blocks: [{ text: "Email:⇥" }] }],
      mode,
    );
    const xml = mainXml(out.next);
    const p = xml.slice(
      xml.lastIndexOf("<w:p>", xml.indexOf("Email:")),
      xml.indexOf("</w:p>", xml.indexOf("Email:")),
    );
    expect(p).toContain(stops);
    expect(p).toMatch(/<w:r><w:rPr><w:rStyle w:val="FormLine"\/><\/w:rPr><w:tab\/><\/w:r>/u);
    expect(p).not.toMatch(/FormLine"\/><\/w:rPr><w:t>/u);
  });

  test("the first words in an empty cell take the look of its paragraph mark", () => {
    const base = open({
      body: tbl([row([cell("Name", "", ARIAL), cell("", RIGHT, ARIAL)])], [3000, 2000]),
    });
    const target = rowsOf(base)[0]?.cells[1]?.[0];
    if (target === undefined) throw new Error("no cell paragraph");
    const out = write(
      base,
      [{ op: "replace_text", anchor: target, expect: "", replace: "Ciara" }],
      mode,
    );
    expect(grid(out.next)).toEqual([["Name", "Ciara"]]);
    expect(newCells(mainXml(out.next), ["Ciara"])).toEqual([{ pPr: RIGHT, rPr: ARIAL }]);
  });
});
