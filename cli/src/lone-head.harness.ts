// ao look names a table whose first row LibreOffice draws alone at a page's foot, and the words the note gives put the
// row, and the line that leads into the table, on the page of its other rows. It runs the real soffice, SOFFICE or the
// one on the PATH.
import { afterEach, beforeAll, expect, it } from "vitest";
import { sofficeOf } from "@agentic-office/host/soffice";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies } from "./testing/files.ts";
import { wordFile } from "./testing/word.ts";

let env: NodeJS.ProcessEnv = {};
beforeAll(() => {
  const real = sofficeOf(process.env);
  if (real === null) throw new Error("the harness needs LibreOffice: set SOFFICE to its soffice");
  env = { PATH: process.env["PATH"] ?? "", SOFFICE: real };
});
afterEach(removeCopies);

/** Every paragraph and row an exact 20 pt high, so an A4 page's 697.9 pt of text holds 34 of them. */
const EXACT = '<w:spacing w:before="0" w:after="0" w:line="400" w:lineRule="exact"/>';
const para = (text: string, bold = false): string =>
  `<w:p><w:pPr>${EXACT}</w:pPr><w:r>${bold ? "<w:rPr><w:b/></w:rPr>" : ""}<w:t>${text}</w:t></w:r></w:p>`;
const row = (cells: readonly string[], bold = false): string =>
  `<w:tr>${cells.map((c) => `<w:tc><w:tcPr><w:tcW w:w="4500" w:type="dxa"/></w:tcPr>${para(c, bold)}</w:tc>`).join("")}</w:tr>`;
const file = (above: number): string =>
  wordFile(
    "Kegs.docx",
    [
      ...Array.from({ length: above }, (_, i) => para(`Keg ${i + 1} is stirred at noon.`)),
      para("The skeins of each keg:"),
      `<w:tbl><w:tblPr><w:tblW w:w="9000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="4500"/><w:gridCol w:w="4500"/></w:tblGrid>`,
      row(["Dye", "Skeins"], true),
      ...["Woad", "Weld", "Madder", "Lichen", "Walnut", "Indigo"].map((d, i) => row([d, `${i + 11}`])),
      "</w:tbl>",
      para("Swill in the beck."),
    ].join(""),
  );

it("names a first row drawn alone, until its words are written", async () => {
  const kegs = file(32);
  const look = async (): Promise<string> => (await runAo(["look", kegs], env)).text;
  await runAo(["open", kegs], env);
  const before = await look();
  expect(before).toMatch(
    /page 1: the table \{\w{6}\}(?: under "[^"]*")? starts at its foot with its first row alone, \{\w{6}\}, the other rows on page 2: \[header row\]/u,
  );
  const lead = /\[keep with next\] on \{(\w{6})\}/u.exec(before)?.[1] ?? "";
  expect(bodyLines(kegs).find((l) => l.startsWith(`{${lead}}`))).toContain("The skeins of each keg:");
  const word = (l: string, w: string): string =>
    l.replace(/^(\{\w{6}\}) (?:\[([^\]]*)\] )?/u, (_, a: string, had?: string) =>
      `${a} [${had === undefined ? w : `${had} · ${w}`}] `,
    );
  editBody(kegs, (ls) =>
    ls.map((l) =>
      l.includes("⟦table") ? word(l, "header row") : l.startsWith(`{${lead}}`) ? word(l, "keep with next") : l,
    ),
  );
  const saved = await runAo(["save", kegs], env);
  expect(saved.exit, saved.text).toBe(0);
  const after = await look();
  expect(after).not.toContain("first row alone");
  expect(after).toMatch(new RegExp(`page 2 · \\{${lead}\\} to`, "u"));
}, 240_000);
