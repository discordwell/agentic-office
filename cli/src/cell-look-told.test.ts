// A cell's leading [ ] of look words a cell does not take, a face among them, is refused with the form that writes
// each, and never written into the cell as its text.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, inserted, removeCopies } from "./testing/files.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const para = (text: string): string =>
  `<w:p><w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;
const row = (cells: readonly string[]): string =>
  `<w:tr>${cells.map((c) => `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr>${para(c)}</w:tc>`).join("")}</w:tr>`;

/** An allotment's plot list: a table of two plots. */
const plots = (): string =>
  wordFile(
    "Plots.docx",
    [
      para("Plots and what they grow."),
      `<w:tbl><w:tblPr><w:tblW w:w="6000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>${row(["Plot", "Crop"])}${row(["Plot 1", "Chard"])}</w:tbl>`,
      para("Rents are due in April."),
    ].join(""),
  );

async function newRow(cell: string): Promise<{ exit: number; text: string; xml: string }> {
  const file = plots();
  expect((await runAo(["open", file], {})).exit).toBe(0);
  editBody(file, inserted("| Plot 1 | Chard |", `| ${cell} | Leeks |`));
  const out = await runAo(["save", file], {});
  return { ...out, xml: mainXml(file) };
}

describe("a new row's cell that opens with a [ ] a cell does not take", () => {
  it("is refused for a face and a space, naming where each goes, and its words are not written as text", async () => {
    const out = await newRow("[Arial 20 pt · 6 pt before] Plot 8");
    expect({
      exit: out.exit,
      said: [
        "[Arial 20 pt · 6 pt before] in a cell is not written",
        "A face goes on the words it marks, as [words]{Arial 20 pt}.",
        "write [cells 6 pt before] on the table's ⟦table⟧ line",
      ].every((s) => out.text.includes(s)),
      literal: out.xml.includes("Arial 20 pt"),
    }).toEqual({ exit: 1, said: true, literal: false });
  });

  it("is refused for a face alone, naming the form", async () => {
    const out = await newRow("[Arial 20 pt] Plot 8");
    expect({
      said: out.text.includes("A face goes on the words it marks, as [words]{Arial 20 pt}."),
      literal: out.xml.includes("Arial 20 pt"),
    }).toEqual({ said: true, literal: false });
  });
});
