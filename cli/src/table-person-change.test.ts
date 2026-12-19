// A table holding a person's pending change. A change of its look or properties shows on no ↳ line, so a look word
// that would rewrite it is refused naming what the agent can do: leave the line and tell the user. Their pending row
// insertion or deletion is a mark of its own in the row's properties, which a look word leaves as it is: the look is
// written, tracked or direct, and their rows stay theirs to decide. A new table that copies a table without a header
// row says so, not that it lays out lines.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { copied, editBody, removeCopies } from "./testing/files.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const BRANNOC = 'w:author="Brannoc Quillet" w:date="2025-06-30T11:20:00Z"';
const W = '<w:tcW w:w="3000" w:type="dxa"/>';
const t = (s: string): string => `<w:p><w:r><w:t>${s}</w:t></w:r></w:p>`;
const cell = (p: string): string => `<w:tc><w:tcPr>${W}</w:tcPr>${p}</w:tc>`;
const row = (trPr: string, ...ps: string[]): string =>
  `<w:tr>${trPr === "" ? "" : `<w:trPr>${trPr}</w:trPr>`}${ps.map(cell).join("")}</w:tr>`;
const GRID = '<w:tblStyle w:val="TableGrid"/><w:tblW w:w="0" w:type="auto"/>';
const table = (tblPr: string, ...rows: string[]): string =>
  `<w:tbl><w:tblPr>${tblPr}</w:tblPr><w:tblGrid>${'<w:gridCol w:w="3000"/>'.repeat(2)}</w:tblGrid>${rows.join("")}</w:tbl>`;
const words = (...ws: string[]): string[] => ws.map(t);
const around = (tbl: string): string => [t("The shed holds these."), tbl, t("Counted each spring.")].join("");

/** The file opened, the table's line given `width 80%` before its other look words, and saved. */
async function widened(file: string, track: boolean): Promise<{ exit: number; text: string }> {
  expect((await runAo(["open", file], {})).exit).toBe(0);
  editBody(file, (ls) => ls.map((l) => l.replace(/^(\{\w+\}) \[/u, "$1 [width 80% · ")));
  return runAo(["save", file, ...(track ? ["--track"] : [])], {});
}

async function heldBy(file: string): Promise<string> {
  const said = await runAo(["bring", file, copied(file, "copy.docx")], {});
  return /now holds (.*?) and/u.exec(said.text)?.[1] ?? said.text;
}

describe("a table holding a person's pending change", () => {
  it.each([false, true])("of its look: a look word is refused, naming what to do (tracked: %s)", async (track) => {
    const was = '<w:tblStyle w:val="TableGrid"/><w:tblW w:w="0" w:type="auto"/>';
    const now = `${GRID}<w:jc w:val="center"/><w:tblPrChange w:id="71" ${BRANNOC}><w:tblPr>${was}</w:tblPr></w:tblPrChange>`;
    const file = wordFile("Shed.docx", around(table(now, row("", ...words("oars", "4")), row("", ...words("rope", "12")))));
    const before = mainXml(file);
    const saved = await widened(file, track);
    expect(saved.exit).toBe(1);
    expect(saved.text).toContain(
      "it would rewrite Brannoc Quillet's pending table format change, which stays theirs and shows on no ↳ line, so no save can accept or reject it: leave the line as it was, and tell the user it waits for them to decide in Word.",
    );
    expect(saved.text).not.toContain("on its ↳ line first");
    expect(mainXml(file)).toBe(before);
  });

  it.each([false, true])("of its rows: a look word is written beside them (tracked: %s)", async (track) => {
    const ins = (id: number, s: string): string => `<w:p><w:ins w:id="${id}" ${BRANNOC}><w:r><w:t>${s}</w:t></w:r></w:ins></w:p>`;
    const del = (id: number, s: string): string => `<w:p><w:del w:id="${id}" ${BRANNOC}><w:r><w:delText>${s}</w:delText></w:r></w:del></w:p>`;
    const rows = [
      row("", ...words("oars", "4")),
      row(`<w:ins w:id="61" ${BRANNOC}/>`, ins(63, "pegs"), ins(64, "40")),
      row(`<w:del w:id="62" ${BRANNOC}/>`, del(65, "rope"), del(66, "12")),
    ];
    const file = wordFile("Shed.docx", around(table(GRID, ...rows)));
    const theirs = "Brannoc Quillet 4";
    expect(await heldBy(file)).toBe(`4 pending changes (${theirs})`);
    const saved = await widened(file, track);
    expect(saved.exit, saved.text).toBe(0);
    expect(saved.text).toContain("table set: 80% of the text width");
    const xml = mainXml(file);
    expect(xml).toContain('<w:tblW w:w="4000" w:type="pct"/>');
    expect(xml).toMatch(new RegExp(`<w:trPr><w:ins w:id="61" ${BRANNOC}/>`, "u"));
    expect(xml).toMatch(new RegExp(`<w:trPr><w:del w:id="62" ${BRANNOC}/>`, "u"));
    expect(await heldBy(file)).toBe(track ? `5 pending changes (Agent 1, ${theirs})` : `4 pending changes (${theirs})`);
  });
});

it("a new table copying a table without a header row says its first row is like the others", async () => {
  const file = wordFile("Shed.docx", around(table(GRID, row("", ...words("oars", "4")), row("", ...words("rope", "12")))));
  expect((await runAo(["open", file], {})).exit).toBe(0);
  editBody(file, (ls) =>
    ls.flatMap((l) => (l.endsWith("Counted each spring.") ? [l, "⟦table⟧", "| day | hands |", "| first | two |"] : [l])),
  );
  const saved = await runAo(["save", file], {});
  expect(saved.exit, saved.text).toBe(0);
  expect(saved.text).toContain(
    "its first row is a row like the others, as that table's first row is ([header row] on its line makes it a header row, repeated on each page)",
  );
  expect(saved.text).not.toContain("lays out lines");
});
