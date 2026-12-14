// Figures a session writes into a table's cells read as finished only when their digits line up: ao look names a table
// where the session wrote figures into three or more cells of a column and they are not set right while their widths
// differ, with the row line's word that sets a cell right, and a total row whose bold label sets it apart while the
// figures the session wrote in it are not bold. A table the session did not write keeps the document's look and is
// never named. A stand-in soffice draws the page.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies } from "./testing/files.ts";
import { drawing } from "./testing/toc.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const PROMPT = "Type here.";
const run = (text: string, bold = false): string =>
  `<w:r>${bold ? "<w:rPr><w:b/></w:rPr>" : ""}<w:t>${text}</w:t></w:r>`;
const cell = (text: string, bold = false): string =>
  `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr><w:p>${run(text, bold)}</w:p></w:tc>`;
const row = (label: string, a: string, b: string, bold = false): string =>
  `<w:tr>${cell(label, bold)}${cell(a)}${cell(b)}</w:tr>`;
const table = (rows: readonly string[]): string =>
  `<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid>${'<w:gridCol w:w="3000"/>'.repeat(3)}</w:tblGrid>${rows.join("")}</w:tbl>`;
const LEAD = "Costs for the kite day.";
const para = (text: string): string => `<w:p>${run(text)}</w:p>`;

const ITEMS = ["Spools of line", "Ripstop cloth", "Spars"];
/** What the session writes in each row: its label, then its two figures. */
const FIGURES: readonly (readonly [string, string, string])[] = [
  ["Spools of line", "1,450", "200"],
  ["Ripstop cloth", "85", "0"],
  ["Spars", "12,300", "75"],
  ["Total", "13,835", "275"],
];
/** The costs form: a header, three items and a total row with a bold label, each figure cell holding its prompt. */
const FORM = table([
  row("Kite part", "Society purse (£)", "Members' share (£)"),
  ...ITEMS.map((i) => row(i, PROMPT, PROMPT)),
  row("Total", PROMPT, PROMPT, true),
]);

/** The file opened, its rows' prompts replaced by the figures as `write` gives each, and saved. */
async function filled(write: (figure: string, total: boolean) => string): Promise<string> {
  const file = wordFile("Kite day costs.docx", `${para(LEAD)}${FORM}`);
  expect((await runAo(["open", file], {})).exit).toBe(0);
  editBody(file, (lines) =>
    lines.map((l) => {
      const f = FIGURES.find(([label]) => l.includes(`| ${label} |`) || l.includes(`**${label}**`));
      if (f === undefined) return l;
      const total = f[0] === "Total";
      return l.replace(
        `| ${PROMPT} | ${PROMPT} |`,
        `| ${write(f[1], total)} | ${write(f[2], total)} |`,
      );
    }),
  );
  const out = await runAo(["save", file], {});
  expect(out.exit, out.text).toBe(0);
  return file;
}

/** The look's notes on tables, and the anchors of the table's line and of the row that holds `words`. */
async function looked(
  file: string,
): Promise<{ notes: string[]; table: string; row: (words: string) => string }> {
  const look = await runAo(
    ["look", file],
    drawing([[LEAD, "Kite part Society purse (£) Members' share (£)"]]),
  );
  expect(look.exit, look.text).toBe(0);
  const lines = bodyLines(file);
  const anchor = (l: string | undefined): string => /^\{([0-9a-z]{6})\}/u.exec(l ?? "")?.[1] ?? "?";
  return {
    notes: look.text.split("\n").filter((l) => l.startsWith("table ")),
    table: anchor(lines.find((l) => l.includes("⟦table"))),
    row: (words) => anchor(lines.find((l) => l.includes(words))),
  };
}

describe("figures a session wrote into a table's cells", () => {
  it("are named once for the table when they sit left with widths that differ, with the word that sets a cell right and the total row's bold", async () => {
    const file = await filled((f) => f);
    const { notes, table, row } = await looked(file);
    expect(notes).toHaveLength(1);
    expect(notes[0]).toMatch(new RegExp(`^table \\{${table}\\}: `, "u"));
    expect(notes[0]).toContain(`under "Society purse (£)" and "Members' share (£)" are set left`);
    expect(notes[0]).toContain("write [right-aligned] before each one's words in its row line");
    expect(notes[0]).toContain(
      `its total row {${row("Total")}} has a bold label and figures that are not: write them bold, as **13,835**`,
    );
  });

  it("are not named once each is set right and the total's figures are bold", async () => {
    const file = await filled((f, total) =>
      total ? `[right-aligned] **${f}**` : `[right-aligned] ${f}`,
    );
    expect((await looked(file)).notes).toEqual([]);
  });
});

describe("a table the session did not write into", () => {
  it("is not named, its figures left as the document sets them", async () => {
    const done = table([
      row("Kite part", "Society purse (£)", "Members' share (£)"),
      ...FIGURES.map(([label, a, b]) => row(label, a, b, label === "Total")),
    ]);
    const file = wordFile("Kite day costs.docx", `${para(LEAD)}${done}`);
    expect((await runAo(["open", file], {})).exit).toBe(0);
    editBody(file, (lines) => lines.map((l) => l.replace("kite day", "kite fair")));
    const out = await runAo(["save", file], {});
    expect(out.exit, out.text).toBe(0);
    expect((await looked(file)).notes).toEqual([]);
  });
});
