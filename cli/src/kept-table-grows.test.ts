// A table kept on one page, as its line says, stays kept on one page with the rows a save adds to it, and the receipt
// says nothing of its last two rows, which it kept before.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies } from "./testing/files.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const para = (text: string, keep = false): string =>
  `<w:p>${keep ? "<w:pPr><w:keepNext/></w:pPr>" : ""}<w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;
const ROWS = [
  ["Tide", "Boat"],
  ["Low", "Gannet"],
  ["High", "Tern"],
];

/** A table whose rows but the last keep with the next: Word keeps it on one page. */
function slipway(): string {
  const cell = (text: string, keep: boolean): string =>
    `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr>${para(text, keep)}</w:tc>`;
  const rows = ROWS.map((r, k) => `<w:tr>${r.map((t) => cell(t, k < ROWS.length - 1)).join("")}</w:tr>`).join("");
  return wordFile(
    "Slipway.docx",
    `${para("Boats leave on the tide.")}<w:tbl><w:tblPr><w:tblW w:w="6000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>${rows}</w:tbl>${para("Ask at the quay.")}`,
  );
}

/** The rows of the table that keep with the next, by their first cell. */
const keeps = (file: string): string[] =>
  [...(/<w:tbl>[\s\S]*?<\/w:tbl>/u.exec(mainXml(file))?.[0] ?? "").matchAll(/<w:tr\b[\s\S]*?<\/w:tr>/gu)].flatMap((m) =>
    m[0].includes("<w:keepNext") ? [/<w:t(?: [^>]*)?>([^<]*)</u.exec(m[0])?.[1] ?? ""] : [],
  );
const line = (file: string): string => bodyLines(file).find((l) => l.includes("⟦table")) ?? "";

async function added(file: string, after: string, ...rows: string[]): Promise<string> {
  editBody(file, (ls) => ls.flatMap((l) => (l.includes(`| ${after} |`) ? [l, ...rows] : [l])));
  const saved = await runAo(["save", file], {});
  expect(saved.exit, saved.text).toBe(0);
  return saved.text;
}

describe("a table kept on one page", () => {
  it.each([
    ["a row at its end", [["High", "| Slack | Skua |"]], ["Tide", "Low", "High"]],
    ["two rows at its end", [["High", "| Slack | Skua |", "| Spring | Petrel |"]], ["Tide", "Low", "High", "Slack"]],
    ["a row at its end, and another in a later save", [["High", "| Slack | Skua |"], ["Slack", "| Spring | Petrel |"]], ["Tide", "Low", "High", "Slack"]],
    ["a row in its middle", [["Low", "| Slack | Skua |"]], ["Tide", "Low", "Slack"]],
  ] as const)("is kept so with %s", async (_, saves, kept) => {
    const file = slipway();
    await runAo(["open", file], {});
    expect(line(file)).toContain("kept on one page");
    for (const [after, ...rows] of saves) expect(await added(file, after, ...rows)).not.toContain("last two rows");
    expect(keeps(file)).toEqual(kept);
    expect(line(file)).toContain("kept on one page");
  });
});
