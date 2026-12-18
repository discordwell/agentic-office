// A row line moved among its table's rows is saved as the move: the row stands where its line does, its cells'
// paragraphs with their styles and lists; tracked, as a deleted row where it stood and an inserted row where it goes.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, reopenedLines, removeCopies } from "./testing/files.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const r = (t: string): string => `<w:r><w:t xml:space="preserve">${t}</w:t></w:r>`;
const p = (t: string, style?: string): string =>
  `<w:p>${style === undefined ? "" : `<w:pPr><w:pStyle w:val="${style}"/></w:pPr>`}${r(t)}</w:p>`;
const cell = (...paras: string[]): string =>
  `<w:tc><w:tcPr><w:tcW w:w="4500" w:type="dxa"/></w:tcPr>${paras.join("")}</w:tc>`;
const row = (...cells: string[]): string => `<w:tr>${cells.join("")}</w:tr>`;
const orchard = (): string =>
  wordFile(
    "Orchard rota.docx",
    [
      p("Orchard rota", "Title"),
      `<w:tbl><w:tblPr><w:tblStyle w:val="TableGrid"/><w:tblW w:w="9000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="4500"/><w:gridCol w:w="4500"/></w:tblGrid>${[
        row(cell(p("Fruit")), cell(p("Note"))),
        row(cell(p("Apples")), cell(p("First"))),
        row(cell(p("Pears")), cell(p("Second"))),
        row(cell(p("Plums")), cell(p("Ripe", "Heading1"), p("picked by hand", "ListBullet"))),
      ].join("")}</w:tbl>`,
      p("End of the rota."),
    ].join(""),
  );

/** The table's rows: each its row mark (ins, del or none) and its cells' paragraphs as "style words". */
function rowsOf(file: string): string[] {
  const tbl = /<w:tbl>[\s\S]*?<\/w:tbl>/u.exec(mainXml(file))?.[0] ?? "";
  return [...tbl.matchAll(/<w:tr\b[\s\S]*?<\/w:tr>/gu)].map((tr) => {
    const trPr = /<w:trPr>[\s\S]*?<\/w:trPr>/u.exec(tr[0])?.[0] ?? "";
    const mark = trPr.includes("<w:ins ") ? "ins " : trPr.includes("<w:del ") ? "del " : "";
    const cells = [...tr[0].matchAll(/<w:tc>[\s\S]*?<\/w:tc>/gu)].map((tc) =>
      [...tc[0].matchAll(/<w:p[ >][\s\S]*?<\/w:p>/gu)]
        .map((m) => {
          const style = /<w:pStyle w:val="([^"]+)"/u.exec(m[0])?.[1] ?? "-";
          const words = [...m[0].matchAll(/<w:(?:t|delText)(?: [^>]*)?>([^<]*)</gu)].map(
            (t) => t[1],
          );
          return `${style} ${words.join("")}`;
        })
        .join(" ¶ "),
    );
    return `${mark}${cells.join(" | ")}`;
  });
}

/** The lines with the Plums row's line cut and pasted above the Apples row's. */
const plumsFirst = (ls: string[]): string[] => {
  const plums = ls.find((l) => l.includes("| Plums |")) ?? "";
  const rest = ls.filter((l) => l !== plums);
  const at = rest.findIndex((l) => l.includes("| Apples |"));
  return [...rest.slice(0, at), plums, ...rest.slice(at)];
};

const PLUMS = "- Plums | Heading1 Ripe ¶ ListBullet picked by hand";

describe("a row line moved within its table", () => {
  it("is saved as the move: the row and its cells' paragraphs where the line stands", async () => {
    const file = orchard();
    await runAo(["open", file], {});
    editBody(file, plumsFirst);
    const saved = await runAo(["save", file], {});
    expect(saved.exit).toBe(0);
    expect(rowsOf(file)).toEqual([
      "- Fruit | - Note",
      PLUMS,
      "- Apples | - First",
      "- Pears | - Second",
    ]);
    const again = await reopenedLines(file);
    const order = ["Fruit", "Plums", "Apples", "Pears"].map((w) =>
      again.findIndex((l) => l.includes(`| ${w} |`)),
    );
    expect(order).toEqual([...order].sort((a, b) => a - b));
  });

  it("tracked, is a deleted row where it stood and an inserted row where it goes", async () => {
    const file = orchard();
    await runAo(["open", file, "--track"], {});
    editBody(file, plumsFirst);
    const saved = await runAo(["save", file], {});
    expect(saved.exit).toBe(0);
    expect(rowsOf(file)).toEqual([
      "- Fruit | - Note",
      `ins ${PLUMS}`,
      "- Apples | - First",
      "- Pears | - Second",
      `del ${PLUMS}`,
    ]);
  });
});
