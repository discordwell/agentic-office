// A column taken out in the same save that changes other cells is deleted from the table, not rebuilt as a new table
// whose cells all take one look, so a right-aligned price column stays right-aligned.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, removeCopies } from "./testing/files.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const cell = (text: string, right = false): string =>
  `<w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/></w:tcPr><w:p>${right ? '<w:pPr><w:jc w:val="right"/></w:pPr>' : ""}<w:r><w:t>${text}</w:t></w:r></w:p></w:tc>`;
const row = (service: string, price: string, margin: string): string =>
  `<w:tr>${cell(service)}${cell(price, true)}${cell(margin)}</w:tr>`;
const TABLE = `<w:tbl><w:tblPr><w:tblW w:w="6000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid>${[
  row("Service", "Price", "Margin"),
  row("Mowing", "$11,550", "34%"),
  row("Pruning", "$3,900", "35%"),
  row("Total", "$15,450", "34%"),
].join("")}</w:tbl>`;
const PARA = "<w:p><w:r><w:t>Prices for the season.</w:t></w:r></w:p>";

describe("a column taken out with other cells changed in the same save", () => {
  it("is deleted from the table, which keeps its other columns' look", async () => {
    const file = wordFile("Proposal.docx", `${PARA}${TABLE}<w:p/>`);
    await runAo(["open", file], {});
    editBody(file, (lines) =>
      lines.map((l) => l.replace(/ \| (Margin|3\d%) \|$/u, " |").replace("$15,450", "$16,450")),
    );
    const saved = await runAo(["save", file], {});
    expect({ exit: saved.exit, text: saved.text }).toMatchObject({ exit: 0 });
    expect(saved.text).not.toContain('deleted "the table"');
    const xml = mainXml(file);
    expect(xml).not.toContain("Margin");
    expect(xml).toContain("$16,450");
    const prices = xml.split("</w:p>").filter((p) => /\$\d/u.test(p));
    expect(prices).toHaveLength(3);
    for (const p of prices) expect(p).toContain('<w:jc w:val="right"/>');
  });
});
