// A change of a table's own properties as Word writes it (the w:tblPrChange, a w:trPrChange in every row and a
// w:tcPrChange in every cell, one author and date) is one pending change to ao, as to Word: ao bring counts it once,
// and accepting or rejecting it takes the rows' and cells' changes with the table's, rejecting giving back the table,
// rows and cells as they were. So it is for a file Word wrote and for one ao saved tracked, merged cells, a row and a
// cell with no properties before, and a row whose own change of height was pending included.
import { readFileSync } from "node:fs";
import { afterEach, describe, expect, it, vi } from "vitest";
import type { OpenDocument } from "@agentic-office/contracts";
import {
  decideRevisions,
  DEFAULT_LIMITS,
  mainDocumentPart,
  mintInitialAnchors,
  openPackage,
  partXml,
  revisionsOf,
} from "@agentic-office/service/core";
import { runAo } from "./cli.ts";
import { copied, editBody, removeCopies } from "./testing/files.ts";
import { tableChanges, tableProps } from "./testing/table-change.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const t = (s: string): string => `<w:p><w:r><w:t>${s}</w:t></w:r></w:p>`;
const LOOK =
  '<w:tblLook w:val="04A0" w:firstRow="1" w:lastRow="0" w:firstColumn="1" w:lastColumn="0"' +
  ' w:noHBand="0" w:noVBand="1"/>';
const OLD_TABLE = `<w:tblW w:w="0" w:type="auto"/>${LOOK}`;
const SIDES = '<w:left w:w="400" w:type="dxa"/><w:right w:w="400" w:type="dxa"/>';
const NEW_TABLE = `<w:tblW w:w="0" w:type="auto"/><w:tblCellMar>${SIDES}</w:tblCellMar>${LOOK}`;
const tcW = (twips: number): string => `<w:tcW w:w="${twips}" w:type="dxa"/>`;
const GRID = `<w:tblGrid>${'<w:gridCol w:w="2000"/>'.repeat(3)}</w:tblGrid>`;

/** A row of a 3-column table: its w:trPr's children (null: none), and each cell's w:tcPr's children and words. */
interface Row {
  readonly trPr: string | null;
  readonly cells: readonly (readonly [string, string])[];
}
const ROWS: readonly Row[] = [
  {
    trPr: "<w:tblHeader/>",
    cells: [
      [`${tcW(4000)}<w:gridSpan w:val="2"/>`, "Zelvory"],
      [tcW(2000), "Pruntle"],
    ],
  },
  {
    trPr: null,
    cells: [
      [`${tcW(2000)}<w:vMerge w:val="restart"/>`, "Skelp"],
      [tcW(2000), "4"],
      [tcW(2000), "9"],
    ],
  },
  {
    trPr: "<w:cantSplit/>",
    cells: [
      [`${tcW(2000)}<w:vMerge/>`, ""],
      [tcW(2000), "7"],
      [tcW(2000), "2"],
    ],
  },
];
const STAMP = 'w:author="Haverl" w:date="2026-03-02T10:00:00Z"';

/**
 * The table between two paragraphs; `changed`, with its side margins changed as Word writes it: the new w:tblPr with
 * the old in its w:tblPrChange, and every row and cell its properties with a change that holds them as they were.
 */
function table(changed: boolean, rows: readonly Row[] = ROWS): string {
  let id = 40;
  const change = (name: string, old: string): string =>
    changed
      ? `<w:${name}Change w:id="${id++}" ${STAMP}><w:${name}>${old}</w:${name}></w:${name}Change>`
      : "";
  const tblPr = changed ? `${NEW_TABLE}${change("tblPr", OLD_TABLE)}` : OLD_TABLE;
  const trs = rows.map((r) => {
    const old = r.trPr ?? "";
    const trPr = r.trPr === null && !changed ? "" : `<w:trPr>${old}${change("trPr", old)}</w:trPr>`;
    const cells = r.cells.map(
      ([tcPr, words]) => `<w:tc><w:tcPr>${tcPr}${change("tcPr", tcPr)}</w:tcPr>${t(words)}</w:tc>`,
    );
    return `<w:tr>${trPr}${cells.join("")}</w:tr>`;
  });
  const body = `<w:tbl><w:tblPr>${tblPr}</w:tblPr>${GRID}${trs.join("")}</w:tbl>`;
  return `${t("Dallowmere stock")}${body}${t("Counted at dusk.")}`;
}

/** The file's main part after accepting or rejecting the one pending change of its table, by its key. */
function decided(file: string, choice: "accept" | "reject"): string {
  const r = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS);
  if (!r.ok) throw new Error(r.refusal.detail);
  let k = 0;
  const entropy = {
    bytes: (n: number) => new Uint8Array(n).map((_, i) => (i === n - 1 ? ++k : 0)),
  };
  const state = { doc: r.doc, anchors: mintInitialAnchors(r.doc, entropy) };
  const [change, ...more] = revisionsOf(r.doc).entries.filter((e) => e.kind === "table_format");
  expect(change).toBeDefined();
  expect(more).toEqual([]);
  if (change === undefined) return "";
  const d = decideRevisions(state, [change.key], choice);
  if (!d.ok) throw new Error(`${choice}: ${d.shape}`);
  const doc: OpenDocument = d.state.doc;
  const read = partXml(doc, mainDocumentPart(doc));
  return read?.ok === true ? read.xml.text : "";
}

const CHANGES = /<w:(?:tblPr|trPr|tcPr)Change\b/u;

/** How many pending changes ao bring says the file holds, and whose, bringing a copy of the file itself. */
async function heldBy(file: string): Promise<string> {
  const said = await runAo(["bring", file, copied(file, "copy.docx")], {});
  return /now holds (.*?) and/u.exec(said.text)?.[1] ?? said.text;
}

describe("a table's change of its own properties, in Word's form", () => {
  it("from Word is one pending change, its rows' and cells' decided with it", async () => {
    const file = wordFile("Dallowmere.docx", table(true));
    expect(tableChanges(mainXml(file))).toMatchObject([{ author: "Haverl", missing: [] }]);
    expect(await heldBy(file)).toBe("1 pending change (Haverl 1)");
    const rejected = decided(file, "reject");
    expect(rejected).not.toMatch(CHANGES);
    expect(tableProps(rejected)).toEqual(tableProps(mainXml(wordFile("was.docx", table(false)))));
    const accepted = decided(file, "accept");
    expect(accepted).not.toMatch(CHANGES);
    expect(tableProps(accepted)).toEqual(tableProps(mainXml(file)));
  });
});

/** The table line's look words with `word` added. */
const looked =
  (word: string) =>
  (ls: string[]): string[] =>
    ls.map((l) => l.replace(/\] ⟦table\b/u, ` · ${word}] ⟦table`));

describe("a table's change of its own properties, saved by ao tracked", () => {
  it("is Word's form and one pending change, merged cells and a bare cell included", async () => {
    const bare = table(false).replace(`<w:tcPr>${tcW(2000)}</w:tcPr>${t("Pruntle")}`, t("Pruntle"));
    const file = wordFile("Dallowmere.docx", bare);
    const before = tableProps(mainXml(file));
    await runAo(["open", file], {});
    editBody(file, looked("gutter 12 pt"));
    expect((await runAo(["save", file, "--track"], {})).text).toContain("table set: gutter 12 pt");
    const changes = tableChanges(mainXml(file));
    expect(changes).toMatchObject([{ author: "Agent", rows: 3, cells: 8, missing: [] }]);
    expect(await heldBy(file)).toBe("1 pending change (Agent 1)");
    const rejected = decided(file, "reject");
    expect(rejected).not.toMatch(CHANGES);
    expect(tableProps(rejected)).toEqual(before);
    const accepted = decided(file, "accept");
    expect(accepted).not.toMatch(CHANGES);
    expect(tableProps(accepted)).toEqual(tableProps(mainXml(file)));
  });

  it("over a row's own pending change of height takes that change into the table's", async () => {
    const file = wordFile("Dallowmere.docx", table(false));
    const before = tableProps(mainXml(file));
    await runAo(["open", file], {});
    vi.stubEnv("SOURCE_DATE_EPOCH", "1772445600");
    const taller = (l: string): string =>
      l.replace(/^(\{\w{6}\}) (\| Skelp \|)/u, "$1 [height 30 pt] $2");
    editBody(file, (ls) => ls.map(taller));
    expect((await runAo(["save", file, "--track"], {})).text).toContain("row height");
    vi.stubEnv("SOURCE_DATE_EPOCH", "1772532000");
    editBody(file, looked("gutter 12 pt"));
    expect((await runAo(["save", file, "--track"], {})).text).toContain("table set: gutter 12 pt");
    expect(tableChanges(mainXml(file))).toMatchObject([{ author: "Agent", missing: [] }]);
    expect(await heldBy(file)).toBe("1 pending change (Agent 1)");
    const rejected = decided(file, "reject");
    expect(rejected).not.toMatch(CHANGES);
    expect(tableProps(rejected)).toEqual(before);
  });
});
