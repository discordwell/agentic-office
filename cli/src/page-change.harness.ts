// A save that makes an A4 page Letter, which is 50 pt shorter: a table that no longer fits at the foot of its page is
// named at its line, as the real LibreOffice, SOFFICE or the one on the PATH, lays the pages out.
import { afterEach, beforeAll, expect, it } from "vitest";
import { para, run, table, word } from "@agentic-office/calls/testing/word";
import { sofficeOf } from "@agentic-office/host/soffice";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies, written } from "./testing/files.ts";

let env: NodeJS.ProcessEnv = {};
beforeAll(() => {
  const real = sofficeOf(process.env);
  if (real === null) throw new Error("the harness needs LibreOffice: set SOFFICE to its soffice");
  env = { PATH: process.env["PATH"] ?? "", SOFFICE: real };
});
afterEach(removeCopies);

/** Rows that differ in more than their figures, as a line that repeats but for those is read as a running head. */
const ROWS = [["Apples", "Picked in May"], ["Pears", "Kept in the cold store"], ["Plums", "Sold by the box"], ["Grapes", "Washed twice"], ["Lemons", "From the south"], ["Melons", "Cut on the day"]];

it("names a table that the change to Letter puts over the end of a page, and none that stays on its page or may break across two", async () => {
  // Each line and each row takes about 22.5 pt: 30 of them fit the 698 pt of an A4 page and not the 648 pt of a Letter one.
  for (const [lines, rows, named] of [[25, 5, true], [24, 6, false], [4, 5, false]] as const) {
    const file = written("Guide.docx", word([...Array.from({ length: lines }, (_, k) => para(run(`Note ${k + 1} on the stock.`))), table(ROWS.slice(0, rows)), para("")].join("")));
    await runAo(["open", file], env);
    editBody(file, (all) => all.map((l) => (l.includes("⟦end of the document⟧") ? l.replace("A4", "Letter") : l)));
    const saved = await runAo(["save", file], env);
    const at = bodyLines(file).findIndex((l) => l.includes("⟦table")) + 1;
    expect([lines, saved.exit, saved.text.includes(`body.md line ${at}: the table now runs from page 1 onto page 2, where it sat on page 1 before`)]).toEqual([lines, 0, named]);
  }
}, 240_000);
