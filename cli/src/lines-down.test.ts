// The lines ao counts on a drawn page are those a reader sees one under another: a table's row, its cells side by side at
// one height, is one line, in a save's note on a new document's last page, in ao look's on a section's end carried over,
// and in both's on a typed page number pushed off its page.
import { rmSync } from "node:fs";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { cannedSoffice, removeCanned } from "./testing/canned-soffice.ts";
import { editBody, inserted, removeCopies, written } from "./testing/files.ts";
import { drawing, para, textPdf } from "./testing/toc.ts";
import { wordFile } from "./testing/word.ts";

afterEach(() => {
  removeCopies();
  removeCanned();
});

/** What each tool is for: a table's rows, a tool and its use side by side. */
const TOOLS: readonly (readonly [string, string])[] = [
  ["Billhook", "splits hazel rods"],
  ["Froe", "cleaves oak laths"],
  ["Adze", "hollows a trough"],
  ["Spokeshave", "rounds a handle"],
  ["Drawknife", "takes off bark"],
  ["Auger", "bores for pegs"],
  ["Beetle", "drives the wedge"],
  ["Scorp", "cleans a bowl"],
  ["Gimlet", "starts a screw"],
  ["Rasp", "shapes a last"],
  ["Mallet", "strikes a chisel"],
  ["Bradawl", "marks a hole"],
  ["Trammel", "draws a wide ring"],
  ["Burnisher", "turns a scraper"],
  ["Plough plane", "cuts a groove"],
];
const side = (rows: readonly (readonly [string, string])[]): string[] =>
  rows.map((r) => r.join("\t"));
const cell = (words: string): string =>
  `<w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>${para(words)}</w:tc>`;
const table = (rows: readonly (readonly [string, string])[]): string =>
  `<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/><w:gridCol w:w="4000"/></w:tblGrid>${rows
    .map((r) => `<w:tr>${r.map(cell).join("")}</w:tr>`)
    .join("")}</w:tbl>`;

describe("a drawn page's lines side by side", () => {
  it("count once in a save's note on a new document's short last page", async () => {
    const file = written("Edges.docx", new Uint8Array());
    rmSync(file);
    expect((await runAo(["new", file], {})).exit).toBe(0);
    editBody(file, (lines) => [
      `⟦table · ${TOOLS.length} rows × 2 columns · no lines⟧`,
      ...TOOLS.map((r) => `| ${r.join(" | ")} |`),
      ...lines.filter((l) => l.includes("end of the document")),
    ]);
    const saved = await runAo(["save", file], drawing([side(TOOLS.slice(0, 12)), side(TOOLS.slice(12))]));
    expect(saved.exit).toBe(0);
    expect(saved.text).toContain("page 2, the last, holds only 3 lines (");
  });

  it("count once in ao look's note on the end of a section carried over", async () => {
    const file = wordFile(
      "Edges.docx",
      `${para("Edged pieces", "Heading1")}${para("Grind each one in winter.")}${table(TOOLS.slice(0, 2))}`,
    );
    expect((await runAo(["open", file], {})).exit).toBe(0);
    const env = drawing([["Edged pieces", "Grind each one in winter."], side(TOOLS.slice(0, 2))]);
    const looked = await runAo(["look", file], env);
    expect(looked.text).toMatch(/page 2: it holds only the end of the section .*, 2 lines carried over/u);
  });

  it("count once in the notes on a typed page number pushed off its page", async () => {
    const [first, second] = [TOOLS.slice(0, 3), TOOLS.slice(3, 6)];
    const ends = (words: string): string =>
      para(words).replace("</w:p>", '<w:r><w:br w:type="page"/></w:r></w:p>');
    const file = wordFile(
      "Edges.docx",
      `${table(first)}${ends("- 1 -")}${para("Dry racks only.")}${table(second)}${ends("- 2 -")}${para("Grease them in spring.")}${para("Wipe the blades.")}${para("- 3 -")}`,
    );
    expect((await runAo(["open", file], {})).exit).toBe(0);
    editBody(file, inserted("Dry racks only.", "Shut the door after."));
    const over = side(second.slice(2));
    const was = [
      [...side(first), "- 1 -"],
      ["Dry racks only.", ...side(second), "- 2 -"],
      ["Grease them in spring.", "Wipe the blades.", "- 3 -"],
    ];
    const now = [
      [...side(first), "- 1 -"],
      ["Dry racks only.", "Shut the door after.", ...side(second.slice(0, 2))],
      [...over, "- 2 -"],
      ["Grease them in spring.", "Wipe the blades.", "- 3 -"],
    ];
    const saved = await runAo(["save", file], cannedSoffice([now, was].map(textPdf)).env);
    expect(saved.exit).toBe(0);
    expect(saved.text).toContain("page 3 holds only the last line of page 2's text and the typed page number");
    expect(saved.text).toContain("make room for 2 lines more on page 2");
  });
});
