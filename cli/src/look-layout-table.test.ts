// A table that lays out lines of the document (Word's Normal Table, as a save gives rows of the document's own lines,
// or one whose line says [no header row]) has no header row to repeat, so ao look does not name it where it runs onto
// the next page; a table of data does. The guide's table line says that rows of the document's own lines make a table
// with no lines and no header row.
import { readFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLinesIn, headlessBreaks, pageSpans } from "./page-lines.ts";
import { removeCopies } from "./testing/files.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

/** A two-language notice laid out in a table of its own lines, five rows, then a closing line. */
const notice = (table: string): string =>
  [
    "{nn0001} # Room card",
    `{nn0002} ${table}`,
    "{nn0003} | Room hours | Horario |",
    "{nn0004} | Open from nine. | Abierto desde las nueve. |",
    "{nn0005} | Closed on Sundays. | Cerrado los domingos. |",
    "{nn0006} | Bring your card. | Traiga su tarjeta. |",
    "{nn0007} | Ask at the desk. | Pregunte en el mostrador. |",
    "{nn0008} Thank you.",
  ].join("\n");
const PAGES = [
  ["Room card", "Room hours Horario", "Open from nine. Abierto desde las nueve."],
  [
    "Closed on Sundays. Cerrado los domingos.",
    "Bring your card. Traiga su tarjeta.",
    "Ask at the desk. Pregunte en el mostrador.",
    "Thank you.",
  ],
];
const breaks = (table: string): string[] => {
  const lines = bodyLinesIn([notice(table)]);
  return headlessBreaks([1, 2], pageSpans(PAGES, lines), lines);
};

describe("ao look at a table that runs onto the next page", () => {
  it("does not ask a table that lays out lines, in Word's Normal Table, for a header row", () => {
    expect(breaks("⟦table · 5 rows × 2 columns · Normal Table⟧")).toEqual([]);
  });

  it("does not ask a table whose line says [no header row] for one", () => {
    expect(breaks("[no header row] ⟦table · 5 rows × 2 columns · Table Grid⟧")).toEqual([]);
  });

  it("still asks a table of data for a header row", () => {
    expect(breaks("⟦table · 5 rows × 2 columns · Table Grid⟧")).toEqual([
      expect.stringContaining('the table {nn0002} under "Room card" runs onto page 2 (3 of its 5 rows)') as unknown,
    ]);
  });
});

it("the guide's table line says rows of the document's own lines make a table with no lines or header row", async () => {
  const p = (s: string): string => `<w:p><w:r><w:t>${s}</w:t></w:r></w:p>`;
  const cell = (s: string): string => `<w:tc>${p(s)}</w:tc>`;
  const file = wordFile(
    "Room card.docx",
    `${p("Room card")}<w:tbl><w:tblPr><w:tblStyle w:val="TableGrid"/></w:tblPr><w:tblGrid><w:gridCol/><w:gridCol/></w:tblGrid><w:tr>${cell("Day")}${cell("Hours")}</w:tr></w:tbl>${p("Thank you.")}`,
  );
  expect((await runAo(["open", file], {})).exit).toBe(0);
  const guide = readFileSync(join(`${file}.ao`, "README.md"), "utf8");
  expect(guide).toMatch(
    /A row is \| cell \| cell \|[^\n]*of \{anchor\} lines, no lines or header row\./u,
  );
});
