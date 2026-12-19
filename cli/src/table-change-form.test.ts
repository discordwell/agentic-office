// A tracked save that changes an old table's own properties writes the change as Word writes the one it counts and
// rejects: the w:tblPrChange in the table's w:tblPr, a w:trPrChange in every row and a w:tcPrChange last in every
// cell, under one author and date. Each look word an old table's line takes, alone and with another, either changes
// no w:tblPr or writes that whole. A table in a cell is not the table's row or cell and gets none of it; a cell that
// holds another author's pending change keeps theirs.
import { readFileSync, rmSync } from "node:fs";
import { afterEach, beforeAll, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, removeCopies, written } from "./testing/files.ts";
import { nestedTables, ROTA, rota } from "./testing/nested.ts";
import { tableChanges } from "./testing/table-change.ts";
import { mainXml, wordFile } from "./testing/word.ts";

const END = "⟦end of the document⟧";

/** A 3 × 3 table saved directly, as ao writes a table of plain rows: the file's bytes. */
let base: Uint8Array;
beforeAll(async () => {
  const file = written("Dallowmere.docx", new Uint8Array());
  rmSync(file);
  expect((await runAo(["new", file], {})).exit).toBe(0);
  editBody(file, (ls) => [
    "Dallowmere stock",
    "[widths 120 pt, 120 pt, 120 pt] ⟦table⟧",
    "| Zelvory | Pruntle | Wexmoor |",
    "| Skelp | 4 | 9 |",
    "| Vintrel | 7 | 2 |",
    "Counted at dusk.",
    ...ls.filter((l) => l.includes(END)),
  ]);
  expect((await runAo(["save", file, "--close"], {})).exit).toBe(0);
  base = new Uint8Array(readFileSync(file));
});
afterEach(removeCopies);

/** An edit of the table line's look words. */
type Edit = (words: string[]) => string[];
const add =
  (word: string): Edit =>
  (ws) => [word, ...ws];
const EDITS: Readonly<Record<string, Edit>> = {
  "no lines": add("no lines"),
  "fixed columns": add("fixed columns"),
  "gutter 12 pt": add("gutter 12 pt"),
  "width 80%": add("width 80%"),
  "Normal Table": add("Normal Table"),
  "no header row": add("no header row"),
  "kept on one page": add("kept on one page"),
  "last rows kept": add("last rows kept"),
  "rows 10 mm": add("rows 10 mm"),
  "cells 6 pt after": add("cells 6 pt after"),
  "cells keep with next taken off": (ws) => ws.filter((w) => w !== "cells keep with next"),
  "widths 100 pt, 140 pt, 180 pt": (ws) =>
    ws.map((w) => (w.startsWith("widths ") ? "widths 100 pt, 140 pt, 180 pt" : w)),
};
/** The words that change the table's own w:tblPr. */
const OWN = new Set(["no lines", "fixed columns", "gutter 12 pt", "width 80%", "Normal Table"]);

/** The base table's line given `edits`, saved tracked: the save's answer and the file's main part. */
async function tracked(edits: readonly string[]) {
  const file = written("Dallowmere.docx", base);
  expect((await runAo(["open", file], {})).exit).toBe(0);
  editBody(file, (ls) =>
    ls.map((l) => {
      const m = /^(\{[0-9a-z]{6}\}) \[([^\]]*)\] (⟦table\b.*)$/u.exec(l);
      if (m === null) return l;
      const was = (m[2] ?? "").split(" · ");
      const words = edits.reduce((ws, e) => (EDITS[e] ?? ((x) => x))(ws), was);
      return `${m[1]} [${words.join(" · ")}] ${m[3]}`;
    }),
  );
  const out = await runAo(["save", file, "--track"], {});
  return { out, xml: mainXml(file) };
}

const words = Object.keys(EDITS);
/** Each two words of which one changes the table's own properties. */
const pairs = words.flatMap((a, i) =>
  words.slice(i + 1).flatMap((b) => (OWN.has(a) || OWN.has(b) ? [[a, b] as const] : [])),
);

describe("a tracked change of an old table's own properties", () => {
  for (const word of words)
    it(`by ${word} is Word's whole form, or no w:tblPrChange`, async () => {
      const { out, xml } = await tracked([word]);
      expect(out.text).not.toMatch(/Not saved|Not written/u);
      expect(out.exit).toBe(0);
      const changes = tableChanges(xml);
      expect(changes.length).toBe(OWN.has(word) ? 1 : 0);
      for (const c of changes) {
        expect(c.author).toBe("Agent");
        expect(c.missing).toEqual([]);
        expect([c.rows, c.cells]).toEqual([3, 9]);
      }
    });

  it("by a look word of the table's own and another in one save is Word's whole form", async () => {
    const wrong: string[] = [];
    for (const pair of pairs) {
      const { out, xml } = await tracked(pair);
      const changes = tableChanges(xml);
      const said = out.exit === 0 ? "" : ` (exit ${out.exit})`;
      if (changes.length !== 1)
        wrong.push(`${pair.join(" + ")}: ${changes.length} tblPrChange${said}`);
      for (const c of changes)
        if (c.missing.length > 0)
          wrong.push(`${pair.join(" + ")}: no change in ${c.missing.join(", ")}${said}`);
    }
    expect(wrong).toEqual([]);
  }, 600_000);
});

/** The first table line's look words with `word` added. */
function looked(word: string): (ls: string[]) => string[] {
  return (ls) => {
    const at = ls.findIndex((l) => /\] ⟦table\b/u.test(l));
    return ls.map((l, k) => (k === at ? l.replace(/\] ⟦table\b/u, ` · ${word}] ⟦table`) : l));
  };
}

describe("a tracked change of a table's own properties, beside other tables and changes", () => {
  it("writes none in a table a cell holds", async () => {
    const file = rota("Plots.docx", ROTA);
    await runAo(["open", file], {});
    editBody(file, looked("gutter 12 pt"));
    expect((await runAo(["save", file, "--track"], {})).text).toContain("table set: gutter 12 pt");
    expect(tableChanges(mainXml(file))).toMatchObject([{ rows: 2, cells: 4, missing: [] }]);
    const inner = nestedTables(file);
    expect(inner.length).toBe(2);
    for (const x of inner) expect(x).not.toMatch(/<w:(?:tblPr|trPr|tcPr)Change\b/u);
  });

  it("leaves another author's pending change of a cell as it was", async () => {
    const cell = (tcPr: string, words: string): string =>
      `<w:tc><w:tcPr>${tcPr}</w:tcPr><w:p><w:r><w:t>${words}</w:t></w:r></w:p></w:tc>`;
    const tcW = '<w:tcW w:w="2400" w:type="dxa"/>';
    const stamp = 'w:author="Haverl" w:date="2026-03-02T10:00:00Z"';
    const theirs =
      `${tcW}<w:shd w:val="clear" w:color="auto" w:fill="FFF2CC"/>` +
      `<w:tcPrChange w:id="31" ${stamp}><w:tcPr>${tcW}</w:tcPr></w:tcPrChange>`;
    const row = (a: string, b: string, first = tcW): string =>
      `<w:tr>${cell(tcW, a)}${cell(first, b)}</w:tr>`;
    const head = '<w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr>';
    const grid = `<w:tblGrid>${'<w:gridCol w:w="2400"/>'.repeat(2)}</w:tblGrid>`;
    const rows = `${row("Skelp", "4")}${row("Vintrel", "7", theirs)}`;
    const file = wordFile("Dallowmere.docx", `<w:tbl>${head}${grid}${rows}</w:tbl><w:p/>`);
    await runAo(["open", file], {});
    editBody(file, looked("gutter 12 pt"));
    expect((await runAo(["save", file, "--track"], {})).text).toContain("table set: gutter 12 pt");
    const xml = mainXml(file);
    expect(tableChanges(xml)).toMatchObject([{ author: "Agent", missing: ["row 2 cell 2"] }]);
    expect(xml).toContain(theirs);
  });
});

