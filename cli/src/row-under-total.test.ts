// A row typed plain under a table's total, whose words are all bold, is a plain row as the rows above the total are; one
// typed in bold there is a total, and a table whose every row is bold gives its new row that look.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies } from "./testing/files.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const cell = (words: string, bold: boolean): string =>
  `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr><w:p>${bold ? "<w:pPr><w:rPr><w:b/><w:bCs/></w:rPr></w:pPr>" : ""}<w:r>${bold ? "<w:rPr><w:b/><w:bCs/></w:rPr>" : ""}<w:t>${words}</w:t></w:r></w:p></w:tc>`;
const row = (words: readonly string[], bold = false): string => `<w:tr>${words.map((w) => cell(w, bold)).join("")}</w:tr>`;
const table = (...rows: string[]): string =>
  `<w:tbl><w:tblPr><w:tblW w:w="6000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>${rows.join("")}</w:tbl><w:p/>`;
const FEES = table(row(["Berth", "Fee"], true), row(["Quay side", "120"]), row(["Slipway", "40"]), row(["All berths", "160"], true));

/** Each row's words, a bold one between stars, once `typed` stands under the row that holds `under`. */
async function saved(body: string, under: string, typed: string, tracked: boolean) {
  const file = wordFile("Berth fees.docx", body);
  expect((await runAo(["open", file, ...(tracked ? ["--track"] : [])], {})).exit).toBe(0);
  editBody(file, (ls) => ls.flatMap((l) => (l.includes(under) ? [l, typed] : [l])));
  const { exit, text } = await runAo(["save", file], {});
  expect(exit, text).toBe(0);
  const rows = [...mainXml(file).matchAll(/<w:tr[ >][\s\S]*?<\/w:tr>/gu)].map(([r]) =>
    [...r.matchAll(/<w:r>[\s\S]*?<\/w:r>/gu)].map(([run]) => {
      const words = /<w:t(?: [^>]*)?>([^<]*)</u.exec(run)?.[1] ?? "";
      return run.includes("<w:b/>") ? `*${words}*` : words;
    }).join(" | "),
  );
  return { rows, line: bodyLines(file).find((l) => l.includes("Checked")) ?? "" };
}

describe.each([["", false], [", tracked", true]] as const)("a row typed under a table's total%s", (_, tracked) => {
  it("is plain where it is typed plain", async () => {
    const { rows, line } = await saved(FEES, "All berths", "| Checked by | Ansel |", tracked);
    expect(rows.at(-1)).toBe("Checked by | Ansel");
    expect(rows.at(-2)).toBe("*All berths* | *160*");
    expect(line).toMatch(/\| Checked by \| Ansel \|$/u);
  });

  it("is bold where it is typed so", async () => {
    const { rows } = await saved(FEES, "All berths", "| **Checked** | **Ansel** |", tracked);
    expect(rows.at(-1)).toBe("*Checked* | *Ansel*");
  });

  it("is as the others in a table whose every row is bold", async () => {
    const all = table(row(["Quay side", "120"], true), row(["Slipway", "40"], true));
    const { rows } = await saved(all, "Slipway", "| Checked by | Ansel |", tracked);
    expect(rows.at(-1)).toBe("*Checked by* | *Ansel*");
  });
});
