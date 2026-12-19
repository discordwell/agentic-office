// A cell note rewritten by a save keeps the looks its words had: Excel writes a note as a bold run of its author's name
// and a run of its words, each in Tahoma 9, and the new words go in those runs, the name's look on the name where the
// new words start with it. The save wrote them bare, which Excel draws in another font.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import {
  DEFAULT_LIMITS,
  openPackage,
  partXml,
  replaceParts,
  savePackage,
} from "@agentic-office/service/core";
import type { PartName } from "@agentic-office/types";
import { writeXlsx, XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { COMMAND_ENV, savedByCommand } from "./testing/command.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const COMMENTS = "/xl/comments1.xml" as PartName;
const TAHOMA = '<sz val="9"/><color indexed="81"/><rFont val="Tahoma"/><family val="2"/>';

/** The comments part's text, or "" where the file has none. */
function commentsOf(file: Uint8Array): string {
  const o = openPackage(file, DEFAULT_LIMITS, ["spreadsheet"]);
  if (!o.ok) throw new Error("the workbook does not open");
  const x = partXml(o.doc, COMMENTS);
  return x?.ok === true ? x.xml.text : "";
}

/** Sheet "Quoins": three stones and their counts, B3's note by Orla Vane as Excel writes one, her name in bold. */
function quoins(): Uint8Array {
  const s = new XSheet("Quoins");
  s.line(1, 1, [{ v: "Stone" }, { v: "Count" }]);
  ["Ashlar", "Rubble", "Flint"].forEach((v, k) => s.line(k + 2, 1, [{ v }, { v: k + 3 }]));
  s.notes.push({ ref: "B3", author: "Orla Vane", text: "counted" });
  const book = writeXlsx({ title: "Quoins", sheets: [s], names: [], date1904: false });
  const o = openPackage(book, DEFAULT_LIMITS, ["spreadsheet"]);
  if (!o.ok) throw new Error("the workbook does not open");
  const was = commentsOf(book);
  const text = was.replace(
    /<text>.*?<\/text>/su,
    `<text><r><rPr><b/>${TAHOMA}</rPr><t>Orla Vane:</t></r><r><rPr>${TAHOMA}</rPr><t xml:space="preserve">\nCount checked on Monday.</t></r></text>`,
  );
  expect(text).not.toBe(was);
  const r = replaceParts(o.doc, [{ part: COMMENTS, text }]);
  if (!r.ok) throw new Error(r.refusal.reason);
  return savePackage(r.doc);
}

describe("a note a save rewrites", () => {
  it("keeps its runs' font, and its name's bold on the name it starts with", async () => {
    const file = written("Quoins.xlsx", quoins());
    await runAo(["open", file], COMMAND_ENV);
    const sheet = join(`${file}.ao`, "sheets", "Quoins.md");
    const text = readFileSync(sheet, "utf8");
    const was = "note on B3 by Orla Vane: Orla Vane:\\nCount checked on Monday.";
    expect(text).toContain(was);
    const now = "note on B3 by Orla Vane: Orla Vane:\\nCount checked on Friday.";
    writeFileSync(sheet, text.replace(was, now));
    await savedByCommand(file);
    expect(commentsOf(new Uint8Array(readFileSync(file)))).toContain(
      `<text><r><rPr><b/>${TAHOMA}</rPr><t xml:space="preserve">Orla Vane:</t></r><r><rPr>${TAHOMA}</rPr><t xml:space="preserve">\nCount checked on Friday.</t></r></text>`,
    );
  });

  it("puts new words that drop the name in the font of the note's words", async () => {
    const file = written("Quoins.xlsx", quoins());
    await runAo(["open", file], COMMAND_ENV);
    const sheet = join(`${file}.ao`, "sheets", "Quoins.md");
    const text = readFileSync(sheet, "utf8");
    const was = "note on B3 by Orla Vane: Orla Vane:\\nCount checked on Monday.";
    writeFileSync(sheet, text.replace(was, "note on B3 by Orla Vane: Recount due."));
    await savedByCommand(file);
    expect(commentsOf(new Uint8Array(readFileSync(file)))).toContain(
      `<text><r><rPr>${TAHOMA}</rPr><t xml:space="preserve">Recount due.</t></r></text>`,
    );
  });
});
