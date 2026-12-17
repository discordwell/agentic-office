// The record of the tables a save kept its last two rows together in follows the file: ao undo of that save takes the
// keep back with it, so a later save that adds a row to the table keeps it again; a keep the agent took off stays off
// through ao open --fresh, which lays the folder out anew from the same session, and through an undo of a later save.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies } from "./testing/files.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const para = (text: string): string =>
  `<w:p><w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;
const cell = (text: string): string =>
  `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr>${para(text)}</w:tc>`;
const TOOLS = ["Spade", "Fork", "Rake", "Hoe", "Shears", "Trowel"];

/** A tool shed's loan book: one table of seven rows, between two lines. */
const loanBook = (): string =>
  wordFile(
    "Loan book.docx",
    [
      para("Tools lent from the shed."),
      `<w:tbl><w:tblPr><w:tblW w:w="6000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>${[
        ["Tool", "Lent to"],
        ...TOOLS.map((t, k) => [t, `Bed ${k + 1}`]),
      ]
        .map((r) => `<w:tr>${r.map(cell).join("")}</w:tr>`)
        .join("")}</w:tbl>`,
      para("Bring each tool back by dusk."),
    ].join(""),
  );

/** Whether the row before the last keeps with the next, as the save's own rule keeps a table it writes. */
const kept = (file: string): boolean => {
  const rows = [...mainXml(file).matchAll(/<w:tr\b[\s\S]*?<\/w:tr>/gu)].map((m) => m[0]);
  return rows.at(-2)?.includes("<w:keepNext/>") === true;
};

/** A tool lent from a new row after the last: a save that adds a row keeps the table. */
const lent = (tool: string, bed: string) => (lines: string[]) =>
  lines.flatMap((l) => (l.includes("| Trowel |") ? [l, `| ${tool} | ${bed} |`] : [l]));

async function run(file: string, ...args: string[]): Promise<void> {
  const out = await runAo([...args, file], {});
  expect(out.exit, out.text).toBe(0);
}

/** The keep taken off the table's line, as an agent writes it. */
const takenOff = (lines: string[]): string[] =>
  lines.map((l) =>
    l.includes("⟦table") ? l.replace("last rows kept · ", "").replace("[last rows kept] ", "") : l,
  );

describe("the record of a table a save kept", () => {
  it("goes with an ao undo of that save, so a later save that adds a row keeps it again", async () => {
    const file = loanBook();
    await run(file, "open");
    editBody(file, lent("Dibber", "Bed 7"));
    await run(file, "save");
    const first = kept(file);
    await run(file, "undo");
    const undone = kept(file);
    editBody(file, lent("Sieve", "Bed 8"));
    await run(file, "save");
    expect({ first, undone, again: kept(file) }).toEqual({
      first: true,
      undone: false,
      again: true,
    });
  });

  it("keeps a keep the agent took off off through ao open --fresh and an undo of a later save", async () => {
    const file = loanBook();
    await run(file, "open");
    editBody(file, lent("Dibber", "Bed 7"));
    await run(file, "save");
    editBody(file, takenOff);
    await run(file, "save");
    const off = kept(file);
    await run(file, "open", "--fresh");
    editBody(file, lent("Sieve", "Bed 8"));
    await run(file, "save");
    const fresh = kept(file);
    await run(file, "undo");
    editBody(file, lent("Edger", "Bed 9"));
    await run(file, "save");
    expect({
      off,
      fresh,
      undone: kept(file),
      line: bodyLines(file).some((l) => l.includes("⟦table") && l.includes("kept")),
    }).toEqual({ off: false, fresh: false, undone: false, line: false });
  });
});
