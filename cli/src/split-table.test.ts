// A short table that starts near a drawn page's foot and ends on the next, as the table for signatures under an
// agreement does, is named by ao look with the word that keeps it whole. Not one that starts higher up, where keeping it
// whole would leave much of the page empty, nor a long one or one kept whole already.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, removeCopies } from "./testing/files.ts";
import { drawing, para } from "./testing/toc.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const LEAD = "Agreed by both:";
const SIGNED = ["For the weaver\tFor the dyer", "Signed\tSigned", "Printed name\tPrinted name", "Role\tRole", "Date\tDate"];
const terms = (n: number): string[] => Array.from({ length: n }, (_, i) => `Term ${i + 1} of the loan.`);

/** A table of these rows, cells parted by tabs; `first`: its first row's own properties, `keep`: each paragraph's. */
function table(rows: readonly string[], first = "", keep = ""): string {
  const cell = (words: string): string =>
    `<w:tc><w:tcPr><w:tcW w:w="4500" w:type="dxa"/></w:tcPr>${para(words).replace("<w:p>", `<w:p><w:pPr>${keep}</w:pPr>`)}</w:tc>`;
  return `<w:tbl><w:tblPr><w:tblW w:w="9000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="4500"/><w:gridCol w:w="4500"/></w:tblGrid>${rows
    .map((r, i) => `<w:tr>${i === 0 ? first : ""}${r.split("\t").map(cell).join("")}</w:tr>`)
    .join("")}</w:tbl>${para("")}`;
}

/** What ao look says of the table under `over` lines and LEAD, its first three rows drawn on page 1. */
async function said(over: number, xml: string, rows = SIGNED, again: string[] = []) {
  const file = wordFile("Loom loan.docx", `${terms(over).map((t) => para(t)).join("")}${para(LEAD)}${xml}`);
  expect((await runAo(["open", file], {})).exit).toBe(0);
  const pages = [[...terms(over), LEAD, ...rows.slice(0, 3)], [...again, ...rows.slice(3)]];
  const looked = await runAo(["look", file], drawing(pages));
  expect(looked.exit).toBe(0);
  const at = (words: string): string =>
    /^\{([0-9a-z]{6})\}/u.exec(bodyLines(file).find((l) => l.includes(words)) ?? "")?.[1] ?? "";
  return {
    notes: looked.text.split("\n").filter((l) => l.includes("splits")),
    table: at("⟦table"),
    lead: at(LEAD),
  };
}

describe("a short table at a page's foot in ao look", () => {
  it("is named where it splits, with the word that keeps it whole and the one for the line over it", async () => {
    const r = await said(28, table(SIGNED));
    expect(r.notes).toEqual([
      `page 1: the table {${r.table}} starts near its foot and splits, its last 2 rows on page 2: [kept on one page] on its ⟦table⟧ line keeps it whole; [keep with next] on {${r.lead}}, the line over the table, takes that line along.`,
    ]);
  });

  it("is named too where its first row repeats on the next page", async () => {
    const head = "<w:trPr><w:tblHeader/></w:trPr>";
    const r = await said(28, table(SIGNED, head), SIGNED, SIGNED.slice(0, 1));
    expect(r.notes).toHaveLength(1);
    expect(r.notes[0]).toContain("its last 2 rows on page 2");
  });

  it("is not named where it starts higher up, is kept whole, or is long", async () => {
    expect((await said(8, table(SIGNED))).notes).toEqual([]);
    expect((await said(28, table(SIGNED, "", "<w:keepNext/>"))).notes).toEqual([]);
    const long = [...SIGNED, "Loom\tLoom", "Heddle\tHeddle", "Treadle\tTreadle", "Bobbin\tBobbin"];
    expect((await said(28, table(long), long)).notes).toEqual([]);
  });
});
