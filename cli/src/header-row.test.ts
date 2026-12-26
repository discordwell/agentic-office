// A table that runs onto another page where its first row does not repeat: ao look names it with the moves its line
// takes, and [header row] on its ⟦table⟧ line makes Word repeat that row.
import { mkdirSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { wordPages } from "./page-lines.ts";
import { bodyLines, editBody, reopenedLines, removeCopies, written } from "./testing/files.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

/** A folder of one body file holding these lines. */
function folderOf(lines: readonly string[]): string {
  const folder = join(dirname(written("seed.txt", new Uint8Array())), "Rota.docx.ao");
  mkdirSync(folder, { recursive: true });
  writeFileSync(join(folder, "body.md"), lines.join("\n"));
  return folder;
}

const ROWS = [
  "{rrrrr1} | Role | Task |",
  "{rrrrr2} | Lead | Opens the room |",
  "{rrrrr3} | Helper | Hands out the sheets |",
  "{rrrrr4} | Reader | Reads the rules aloud |",
];
const lines = (table: string): string[] => [
  "{ppppp1} # Exam day",
  `{ttttt1} ${table}`,
  ...ROWS,
  "{ppppp2} Questions go to the office.",
];
const PLAIN = "⟦table · 4 rows × 2 columns · Table Grid⟧";
const HEADED = "⟦table · 4 rows × 2 columns · header row · Table Grid⟧";

describe("a table that runs onto the next page", () => {
  it("is named, with the rows there and the moves, when its first row does not repeat there", () => {
    const body = [
      ["Exam day", "Role Task", "Lead Opens the room"],
      [
        "Helper Hands out the sheets",
        "Reader Reads the rules aloud",
        "Questions go to the office.",
      ],
    ];
    const said = wordPages(body, [1, 2], folderOf(lines(PLAIN))).breaks;
    expect(said).toHaveLength(1);
    expect(said[0]).toMatch(/^page 1: the table \{ttttt1\} under "Exam day" runs onto page 2 \(2 of its 4 rows\)/u);
    expect(said[0]).toContain("[header row]");
    expect(said[0]).toContain("[kept on one page]");
  });

  it("is not named when its first row repeats, or when it ends where the page ends", () => {
    const repeated = [
      ["Exam day", "Role Task", "Lead Opens the room"],
      [
        "Role Task",
        "Helper Hands out the sheets",
        "Reader Reads the rules aloud",
        "Questions go to the office.",
      ],
    ];
    expect(wordPages(repeated, [1, 2], folderOf(lines(HEADED))).breaks).toEqual([]);
    const ends = [
      [
        "Exam day",
        "Role Task",
        "Lead Opens the room",
        "Helper Hands out the sheets",
        "Reader Reads the rules aloud",
      ],
      ["Questions go to the office."],
    ];
    // The note that opens page 2 is a fault of its own (table-note-break.test.ts); the table runs onto no page.
    const said = wordPages(ends, [1, 2], folderOf(lines(PLAIN))).breaks;
    expect(said.filter((s) => s.includes("runs onto"))).toEqual([]);
  });
});

const cell = (t: string): string => `<w:tc><w:p><w:r><w:t>${t}</w:t></w:r></w:p></w:tc>`;
const row = (a: string, b: string): string => `<w:tr>${cell(a)}${cell(b)}</w:tr>`;
const TABLE = `<w:p><w:r><w:t>Exam day</w:t></w:r></w:p><w:tbl><w:tblPr><w:tblW w:w="4000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid>${row("Role", "Task")}${row("Lead", "Opens the room")}${row("Helper", "Hands out the sheets")}</w:tbl><w:p><w:r><w:t>Questions go to the office.</w:t></w:r></w:p>`;

describe("[header row] on a table's line", () => {
  it("makes the table's first row repeat at the top of each page, and only that row", async () => {
    const file = wordFile("Rota.docx", TABLE);
    await runAo(["open", file], {});
    expect(bodyLines(file).find((l) => l.includes("⟦table"))).not.toContain("header row");
    // The line may show look words, as its widths: the word goes in with them.
    editBody(file, (ls) =>
      ls.map((l) =>
        l.replace(
          /^(\{[0-9a-z]{6}\}) (?:\[([^\]]*)\] )?⟦table/u,
          (_m, a: string, words?: string) =>
            `${a} [${words === undefined ? "" : `${words} · `}header row] ⟦table`,
        ),
      ),
    );
    const saved = await runAo(["save", file], {});
    expect(saved.exit).toBe(0);
    expect(saved.text).toContain("first row repeats");
    const rows = [...mainXml(file).matchAll(/<w:tr\b[\s\S]*?<\/w:tr>/gu)].map((m) =>
      m[0].includes("<w:tblHeader/>"),
    );
    expect(rows).toEqual([true, false, false]);
    expect((await reopenedLines(file)).find((l) => l.includes("⟦table"))).toContain(
      " · header row · ",
    );
  });
});
