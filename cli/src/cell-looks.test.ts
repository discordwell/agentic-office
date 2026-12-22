// A table cell's own fill and its vertical merge, shown in its row line and written by a save: [shaded RRGGBB] before
// a cell's words, ⟨merged above⟩ for a cell merged into the one above, ⟨merged⟩ for one covered across columns.
import { readFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, inserted, reopenedLines, removeCopies } from "./testing/files.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const shd = (fill: string): string => `<w:shd w:val="clear" w:color="auto" w:fill="${fill}"/>`;
const cell = (text: string, props = ""): string =>
  `<w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/>${props}</w:tcPr><w:p>${text === "" ? "" : `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`}</w:p></w:tc>`;
const row = (...cells: string[]): string => `<w:tr>${cells.join("")}</w:tr>`;
const TIME = shd("F2F2F2");
/** A timetable: a filled head, a booking over two rows, a free slot and a row across both columns. */
const TABLE = `<w:p><w:r><w:t>Bookings</w:t></w:r></w:p><w:tbl><w:tblPr><w:tblW w:w="4000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid>${row(
  cell("Time", shd("E7E6E6")),
  cell("Hall", shd("E7E6E6")),
)}${row(cell("09:00", TIME), cell("Yoga", `<w:vMerge w:val="restart"/>${shd("D9EAD3")}`))}${row(
  cell("09:30", TIME),
  cell("", `<w:vMerge/>${shd("D9EAD3")}`),
)}${row(cell("10:00", TIME), cell("Free"))}${row(cell("Closed", '<w:gridSpan w:val="2"/>'))}</w:tbl><w:p/>`;

/** A second table: a head, a row across both columns, and a room under it. */
const ROOMS = `<w:p><w:r><w:t>Rooms</w:t></w:r></w:p><w:tbl><w:tblPr><w:tblW w:w="4000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid>${row(
  cell("Room"),
  cell("Floor"),
)}${row(cell("Closed for works", '<w:gridSpan w:val="2"/>'))}${row(cell("Hall A"), cell("Ground"))}</w:tbl><w:p/>`;

/**
 * Each cell of the main part's tables that continues a vertical merge with no merged cell of its columns above it,
 * as "row r column c": Word and LibreOffice draw such a cell apart, or drop it.
 */
function mergesHold(file: string): string[] {
  const out: string[] = [];
  for (const tbl of mainXml(file).split("</w:tbl>")) {
    let above = new Map<string, boolean>();
    tbl.split("</w:tr>").forEach((tr, r) => {
      const now = new Map<string, boolean>();
      let col = 1;
      for (const tc of tr.split("</w:tc>").slice(0, -1)) {
        const span = Number(/<w:gridSpan w:val="(\d+)"/u.exec(tc)?.[1] ?? "1");
        const merge = /<w:vMerge w:val="restart"\/>/u.test(tc)
          ? "restart"
          : /<w:vMerge\/>|<w:vMerge w:val="continue"\/>/u.test(tc)
            ? "continue"
            : null;
        const key = `${col}:${span}`;
        if (merge === "continue" && above.get(key) !== true) out.push(`row ${r + 1} column ${col}`);
        now.set(key, merge !== null);
        col += span;
      }
      above = now;
    });
  }
  return out;
}

const lineWith = (lines: readonly string[], words: string): string =>
  lines.find((l) => l.includes(words)) ?? "";
/** The cells, by place, of the main part's row that holds a run of text `words`: a change's time is no such run. */
const cellsOf = (file: string, words: string): string[] => {
  const tr = mainXml(file)
    .split("</w:tr>")
    .find((r) => r.includes(`>${words}<`));
  return (tr ?? "").split("</w:tc>").slice(0, -1);
};
const readme = (file: string): string => readFileSync(join(`${file}.ao`, "README.md"), "utf8");

describe("a table cell's fill and vertical merge", () => {
  it("a row line shows a cell's own fill, a cell merged into the one above and one covered across columns", async () => {
    const file = wordFile("Timetable.docx", TABLE);
    await runAo(["open", file], {});
    const lines = bodyLines(file);
    expect(lineWith(lines, "Yoga")).toMatch(
      /\| \[shaded F2F2F2\] 09:00 \| \[shaded D9EAD3\] Yoga \|$/u,
    );
    expect(lineWith(lines, "09:30")).toMatch(/\| \[shaded F2F2F2\] 09:30 \| ⟨merged above⟩ \|$/u);
    expect(lineWith(lines, "Free")).toMatch(/\| \[shaded F2F2F2\] 10:00 \| Free \|$/u);
    expect(lineWith(lines, "Closed")).toMatch(/\| Closed \| ⟨merged⟩ \|$/u);
  });

  it("a fill written in a cell's [ ] is saved as the cell's own, and taken off with its word", async () => {
    const file = wordFile("Timetable.docx", TABLE);
    await runAo(["open", file], {});
    editBody(file, (ls) =>
      ls.map((l) =>
        l
          .replace("| Free |", "| [shaded FCE5CD] Pilates |")
          .replace("[shaded E7E6E6] Time", "Time"),
      ),
    );
    const saved = await runAo(["save", file], {});
    expect(saved.exit).toBe(0);
    expect(saved.text).toContain("shaded FCE5CD");
    expect(cellsOf(file, "Pilates")[1]).toContain('w:fill="FCE5CD"');
    expect(cellsOf(file, "Time")[0]).not.toContain("<w:shd");
    expect(cellsOf(file, "Time")[1]).toContain('w:fill="E7E6E6"');
    const again = await reopenedLines(file);
    expect(lineWith(again, "Pilates")).toContain("| [shaded FCE5CD] Pilates |");
  });

  it("⟨merged above⟩ typed in a cell merges it into the cell above, its words gone, the merge's fill its own", async () => {
    const file = wordFile("Timetable.docx", TABLE);
    await runAo(["open", file], {});
    editBody(file, (ls) => ls.map((l) => l.replace("| Free |", "| ⟨merged above⟩ |")));
    const saved = await runAo(["save", file], {});
    expect(saved.exit).toBe(0);
    expect(saved.text).toContain(
      `cell 2's block now covers 3 rows, "09:00" to "10:00", where it covered 2 rows, "09:00" to "09:30"`,
    );
    const merged = cellsOf(file, "10:00")[1] ?? "";
    expect(merged).toMatch(/<w:vMerge\/>/u);
    expect(merged).toContain('w:fill="D9EAD3"');
    expect(merged).not.toContain("Free");
    const again = await reopenedLines(file);
    expect(lineWith(again, "10:00")).toMatch(/\| ⟨merged above⟩ \|$/u);
  });

  it("words or | | in place of ⟨merged above⟩ split the cell off, and a merge left with one cell ends", async () => {
    const file = wordFile("Timetable.docx", TABLE);
    await runAo(["open", file], {});
    editBody(file, (ls) => ls.map((l) => l.replace("| ⟨merged above⟩ |", "| |")));
    const saved = await runAo(["save", file], {});
    expect(saved.exit).toBe(0);
    expect(saved.text).toContain(`cell 2 no longer covers 2 rows, "09:00" to "09:30" in one block`);
    const split = cellsOf(file, "09:30")[1] ?? "";
    expect(split).not.toContain("vMerge");
    expect(split).toContain('w:fill="D9EAD3"');
    expect(cellsOf(file, "Yoga")[1]).not.toContain("vMerge");
    const again = await reopenedLines(file);
    expect(lineWith(again, "09:30")).toMatch(/09:30 \| \[shaded D9EAD3\] \|$/u);
    expect(lineWith(again, "Yoga")).toContain("| [shaded D9EAD3] Yoga |");
  });

  it("a file that tracks changes records a fill and a merge as the cells' property changes", async () => {
    const file = wordFile("Timetable.docx", TABLE);
    await runAo(["open", file, "--track"], {});
    editBody(file, (ls) =>
      ls.map((l) =>
        l
          .replace("| Free |", "| ⟨merged above⟩ |")
          .replace("[shaded E7E6E6] Hall", "[shaded CFE2F3] Hall"),
      ),
    );
    const saved = await runAo(["save", file], {});
    expect(saved.exit).toBe(0);
    expect(cellsOf(file, "Hall")[1]).toMatch(
      /w:fill="CFE2F3".*<w:tcPrChange [^>]*w:author="Agent"[^>]*>.*w:fill="E7E6E6"/u,
    );
    expect(cellsOf(file, "10:00")[1]).toMatch(/<w:vMerge\/>.*<w:tcPrChange [^>]*w:author="Agent"/u);
  });

  it("a new row copies the fills of the row it is like, and a fill word on its cell sets that cell's", async () => {
    const file = wordFile("Timetable.docx", TABLE);
    await runAo(["open", file], {});
    editBody(file, inserted("10:00", "| 10:30 | [shaded CFE2F3] Chess |"));
    const saved = await runAo(["save", file], {});
    expect(saved.exit).toBe(0);
    const added = cellsOf(file, "Chess");
    expect(added[0]).toContain('w:fill="F2F2F2"');
    expect(added[1]).toContain('w:fill="CFE2F3"');
    const again = await reopenedLines(file);
    expect(lineWith(again, "Chess")).toMatch(
      /\| \[shaded F2F2F2\] 10:30 \| \[shaded CFE2F3\] Chess \|$/u,
    );
  });

  it("the guide says how to fill and merge cells where the document has a table, and not where it has none", async () => {
    const table = wordFile("Timetable.docx", TABLE);
    await runAo(["open", table], {});
    expect(readme(table)).toMatch(/\[shaded RRGGBB\].*⟨merged above⟩/u);
    const plain = wordFile("Note.docx", "<w:p><w:r><w:t>No table here.</w:t></w:r></w:p>");
    await runAo(["open", plain], {});
    expect(readme(plain)).not.toContain("⟨merged above⟩");
  });

  it("a new row inside a vertical merge continues it, and the merge keeps its first cell", async () => {
    const empty = wordFile("Timetable.docx", TABLE);
    await runAo(["open", empty], {});
    editBody(empty, inserted("09:00", "| 09:15 | |"));
    const saved = await runAo(["save", empty], {});
    expect(cellsOf(empty, "Yoga")[1]).toContain('<w:vMerge w:val="restart"/>');
    expect(saved.exit, saved.text).toBe(0);
    expect(cellsOf(empty, "09:15")[1]).toMatch(/<w:vMerge\/>/u);
    expect(mergesHold(empty)).toEqual([]);
    // Words in the new row's merged cell: the row is refused, and the merge stays whole.
    const worded = wordFile("Timetable.docx", TABLE);
    await runAo(["open", worded], {});
    editBody(worded, inserted("09:00", "| 09:15 | Tai chi |"));
    const refused = await runAo(["save", worded], {});
    expect(refused.text).toContain("continues the vertical merge of the cell above it");
    expect(cellsOf(worded, "Yoga")[1]).toContain('<w:vMerge w:val="restart"/>');
    expect(mergesHold(worded)).toEqual([]);
  });

  it("⟨merged above⟩ typed under a new row joins the new row's cell", async () => {
    const file = wordFile("Timetable.docx", TABLE);
    await runAo(["open", file], {});
    editBody(file, (ls) =>
      inserted("09:30", "| 09:45 | |")(ls).map((l) => l.replace("| Free |", "| ⟨merged above⟩ |")),
    );
    const saved = await runAo(["save", file], {});
    expect(mergesHold(file)).toEqual([]);
    expect(cellsOf(file, "09:45")[1]).toContain('<w:vMerge w:val="restart"/>');
    expect(cellsOf(file, "10:00")[1]).toMatch(/<w:vMerge\/>.*<w:p><\/w:p>/u);
    expect(saved.text).toContain('"Free" → ""');
  });

  it("a ⟨merged above⟩ that cannot merge is refused on its own line, and every other cell change saves", async () => {
    const file = wordFile("Timetable.docx", `${TABLE}${ROOMS}`);
    await runAo(["open", file], {});
    editBody(file, (ls) =>
      ls.map((l) =>
        l
          .replace("[shaded E7E6E6] Hall", "⟨merged above⟩")
          .replace("| Free |", "| [shaded FCE5CD] Free |")
          .replace("| Ground |", "| ⟨merged above⟩ |")
          .replace("| Room |", "| [shaded CFE2F3] Room |"),
      ),
    );
    const lines = bodyLines(file);
    const at = (words: string): number => lines.findIndex((l) => l.includes(words)) + 1;
    const saved = await runAo(["save", file], {});
    expect(cellsOf(file, "Free")[1]).toContain('w:fill="FCE5CD"');
    expect(cellsOf(file, "Room")[0]).toContain('w:fill="CFE2F3"');
    expect(cellsOf(file, "Time")[1]).toContain("Hall");
    expect(cellsOf(file, "Hall A")[1]).toContain("Ground");
    expect(mergesHold(file)).toEqual([]);
    expect(saved.text).toMatch(
      new RegExp(
        `line ${at("Time")}\\b[^\\n]*first row[\\s\\S]*line ${at("Hall A")}\\b[^\\n]*other columns`,
        "u",
      ),
    );
  });

  it("a cell split off a merge keeps the fill it showed, unless the merge's first cell changes its fill", async () => {
    const file = wordFile("Timetable.docx", TABLE);
    await runAo(["open", file], {});
    editBody(file, (ls) => ls.map((l) => l.replace("| ⟨merged above⟩ |", "| Pilates |")));
    const saved = await runAo(["save", file], {});
    expect(saved.exit, saved.text).toBe(0);
    expect(cellsOf(file, "Pilates")[1]).toContain('w:fill="D9EAD3"');
    expect(saved.text).toContain(`cell 2 no longer covers 2 rows, "09:00" to "09:30" in one block`);
    expect(saved.text).not.toContain("fill taken off");
    const plain = wordFile("Timetable.docx", TABLE);
    await runAo(["open", plain], {});
    editBody(plain, (ls) =>
      ls.map((l) =>
        l.replace("[shaded D9EAD3] Yoga", "Yoga").replace("| ⟨merged above⟩ |", "| Pilates |"),
      ),
    );
    const both = await runAo(["save", plain], {});
    expect(both.exit, both.text).toBe(0);
    expect(cellsOf(plain, "Yoga")[1]).not.toContain("<w:shd");
    expect(cellsOf(plain, "Pilates")[1]).not.toContain("<w:shd");
  });
});
