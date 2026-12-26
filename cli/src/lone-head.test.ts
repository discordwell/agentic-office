// A table whose first row ends a drawn page alone, its other rows on the next page, is named by ao look with the words
// that mend it: [header row] on its ⟦table⟧ line, which keeps the row with the row under it as a new table's is kept,
// and [keep with next] on the short line that leads into the table, which would else stay behind.
import { mkdirSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { wordPages } from "./page-lines.ts";
import { bodyLines, editBody, removeCopies, written } from "./testing/files.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

/** A folder of one body file holding these lines. */
function folderOf(lines: readonly string[]): string {
  const folder = join(dirname(written("seed.txt", new Uint8Array())), "Kegs.docx.ao");
  mkdirSync(folder, { recursive: true });
  writeFileSync(join(folder, "body.md"), lines.join("\n"));
  return folder;
}

const HEAD = "| [shaded E2EFD9] **Keg** | [shaded E2EFD9] **Skeins** |";
const kegs = (table: string, head = HEAD, lead = "The skeins of each keg:"): string[] => [
  "{ppppp1} # Kegs",
  `{ppppp2} ${lead}`,
  `{ttttt1} ${table}`,
  `{rrrrr1} ${head}`,
  "{rrrrr2} | Woad | 12 |",
  "{rrrrr3} | Weld | 9 |",
  "{ppppp3} Swill in the beck.",
];
const LINED = "⟦table · 3 rows × 2 columns · Table Grid⟧";
const PLAIN = "⟦table · 3 rows × 2 columns · Normal Table⟧";
/** The pages as drawn, a line a cell: the last cell's word stands in the line over the table too. */
const alone = [
  ["Kegs", "The skeins of each keg:", "Keg", "Skeins"],
  ["Woad 12", "Weld 9", "Swill in the beck."],
];
const said = (body: readonly string[], drawn: readonly (readonly string[])[]): readonly string[] =>
  wordPages(drawn, [1, 2], folderOf(body)).breaks;

describe("ao look at a table's first row alone at a page's foot", () => {
  it("names it once, with the words that keep it and the line over it with the table", () => {
    const note =
      "page 1: the table {ttttt1} under \"Kegs\" starts at its foot with its first row alone, {rrrrr1}, the other rows on page 2: [header row] on its ⟦table⟧ line takes that row to page 2 with them and repeats it at the top of each page; [kept on one page] keeps the table on one page where it fits; [keep with next] on {ppppp2}, the line over the table, takes that line along.";
    expect(said(kegs(LINED), alone)).toEqual([note]);
    // A table with no style lays out lines, but not where its first row looks a header's.
    expect(said(kegs(PLAIN), alone)).toEqual([note]);
  });

  it("names the heading over that line too, which it would else leave alone at the foot, where Word does not keep it", () => {
    const page = [["Skeins are counted on Mondays.", ...(alone[0] ?? [])], alone[1] ?? []];
    const under = (head: string, lead?: string): string => {
      const [, ...rest] = kegs(LINED, HEAD, lead);
      return said(["{ppppp0} Skeins are counted on Mondays.", `{ppppp1} ${head}`, ...rest], page).join("\n");
    };
    expect(under("# Kegs")).toContain(
      "; [keep with next] on {ppppp1}, {ppppp2}, the lines over the table, takes those lines along.",
    );
    expect(under("[keep with next] # Kegs")).toContain(
      "; [keep with next] on {ppppp2}, the line over the table, takes that line along.",
    );
    expect(under("# Kegs", "[keep with next] The skeins of each keg:")).toContain(
      "; [keep with next] on {ppppp1}, the heading over the table, takes that line along.",
    );
  });

  it("names no line over the table that is kept already, nor a table where the pages do not show it", () => {
    const kept = said(kegs(LINED, HEAD, "[keep with next] The skeins of each keg:"), alone);
    expect(kept).toHaveLength(1);
    expect(kept[0]).toContain("with its first row alone");
    expect(kept[0]).not.toContain("the line over the table");
    const two = [[...(alone[0] ?? []), "Woad 12"], ["Weld 9", "Swill in the beck."]];
    const none = [
      said(kegs(LINED), two),
      said(kegs(PLAIN, "| Keg | Skeins |"), alone),
      said(kegs(LINED), [["Kegs", "The skeins of each keg:"], ["Keg Skeins", "Woad 12", "Weld 9"]]),
    ].flat();
    expect(none.filter((s) => s.includes("first row alone"))).toEqual([]);
  });
});

describe("[header row] on a table's line", () => {
  const row = (...cells: string[]): string =>
    `<w:tr>${cells.map((c) => `<w:tc><w:tcPr><w:tcW w:w="4500" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>${c}</w:t></w:r></w:p></w:tc>`).join("")}</w:tr>`;
  const table = `<w:tbl><w:tblPr><w:tblW w:w="9000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="4500"/><w:gridCol w:w="4500"/></w:tblGrid>${row("Keg", "Skeins")}${row("Woad", "12")}${row("Weld", "9")}</w:tbl><w:p><w:r><w:t>Swill in the beck.</w:t></w:r></w:p>`;

  /** The kegs' table given [header row] and saved: the receipt, and its rows as the file has them. */
  async function headed(track: readonly string[]) {
    const file = wordFile("Kegs.docx", table);
    await runAo(["open", file, ...track], {});
    editBody(file, (ls) =>
      ls.map((l) => l.replace(/^(\{\w+\}) (?:\[([^\]]*)\] )?⟦table/u, "$1 [header row · $2] ⟦table").replace(" · ] ", "] ")),
    );
    const saved = await runAo(["save", file], {});
    expect(saved.exit, saved.text).toBe(0);
    expect(bodyLines(file).find((l) => l.includes("⟦table"))).toContain("· header row ·");
    const rows = mainXml(file).match(/<w:tr\b[\s\S]*?<\/w:tr>/gu) ?? [];
    expect(rows.map((r) => r.includes("<w:tblHeader/>"))).toEqual([true, false, false]);
    return { said: saved.text, keeps: rows.map((r) => (r.match(/<w:keepNext\/>/gu) ?? []).length) };
  }

  it("keeps the first row with the row under it, and the receipt says so", async () => {
    const { said: text, keeps } = await headed([]);
    expect(keeps).toEqual([2, 0, 0]);
    expect(text).toContain("its header row kept with the row under it");
    expect(text).not.toContain("its last two rows");
  });

  it("is one tracked change of the row in a tracked save, not one of each of its cells too", async () => {
    const { said: text, keeps } = await headed(["--track"]);
    expect(keeps).toEqual([0, 0, 0]);
    expect(text).toContain("1 tracked change (1 format change");
    expect(text).not.toContain("kept with the row under it");
  });
});
