// A table whose style draws its header row, total row, first or last column in bold words: marking or unmarking the
// header row, and a row or column added or deleted at the edge the style marks, are written, though they change how
// the style draws cells the save's lines do not name.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { DEFAULT_LIMITS, openPackage, partXml } from "@agentic-office/service/core";
import type { PartName } from "@agentic-office/types";
import { afterEach, describe, expect, it } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { partsRewritten } from "./testing/decks.ts";
import { removeCopies, written } from "./testing/files.ts";
import { rowsPut } from "./testing/state-table.ts";

afterEach(removeCopies);

/** A deck whose slide 2 holds a table with the flags given, in a style whose every edge band has bold words. */
async function deck(flags: string): Promise<string> {
  const file = written("Gantry.pptx", new Uint8Array());
  rmSync(file);
  expect((await ao("new", file)).exit).toBe(0);
  const layout = /^- "([^"]+)": title, content · /mu.exec(readFileSync(join(`${file}.ao`, "theme.md"), "utf8"))?.[1] ?? "";
  const rows = ["lift | may | june | both", "north mast | 4 | 7 | 11", "tail winch | 2 | 9 | 11", "sum | 6 | 16 | 22"].map((r) => `  | ${r} |`);
  writeFileSync(join(`${file}.ao`, "slides/01a.md"), [`# slide · layout "${layout}"`, "title: lifts by month", "content:", "  table", ...rows, ""].join("\n"));
  expect((await ao("save", file)).exit).toBe(0);
  await ao("close", file);
  const bold = ["lastCol", "firstCol", "lastRow"].map((b) => `<a:${b}><a:tcTxStyle b="on"/><a:tcStyle/></a:${b}>`).join("");
  const marked = partsRewritten(
    readFileSync(file),
    (d) => [...(d.slides[1] === undefined ? [] : [d.slides[1].part]), "/ppt/tableStyles.xml" as PartName],
    (xml) => xml.replace(/<a:tblPr\b[^>]*>/u, `<a:tblPr${flags}>`).replace("<a:firstRow>", `${bold}<a:firstRow>`),
  );
  writeFileSync(file, marked);
  expect((await ao("open", file)).exit).toBe(0);
  return file;
}

/** The saved table's start tag of properties, then each row's words; its style alone draws them bold. */
function table(file: string): string[] {
  const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["presentation"]);
  const read = opened.ok ? partXml(opened.doc, "/ppt/slides/slide2.xml") : null;
  const xml = read?.ok === true ? read.xml.text : "";
  expect(xml).not.toMatch(/<a:rPr\b[^>]* b="/u);
  const rows = [...xml.matchAll(/<a:tr\b.*?<\/a:tr>/gsu)].map((r) => [...r[0].matchAll(/<a:t>([^<]*)<\/a:t>/gu)].map((t) => t[1] ?? "").join(" | "));
  return [/<a:tblPr\b[^>]*>/u.exec(xml)?.[0] ?? "", ...rows];
}

/** A save that writes every line, after which there is nothing more to save. */
async function saved(file: string): Promise<string> {
  const s = await ao("save", file);
  expect(s.text).not.toMatch(/not written/iu);
  expect(s.exit).toBe(0);
  expect((await ao("save", file)).text).toMatch(/^Nothing to save/u);
  return s.text;
}

const LINE = /^\{[a-z0-9]+\} content · table /u;

describe("a table whose style bolds the words of its marked rows and columns", () => {
  it("is marked with a header row, once its line loses `no header row marked`", async () => {
    const file = await deck(' bandRow="1"');
    rowsPut(file, 2, LINE, (l) => [l.replace(" · no header row marked", "")]);
    await saved(file);
    expect(table(file)[0]).toBe('<a:tblPr firstRow="1" bandRow="1">');
  });

  it("loses its header row's mark once its line says so", async () => {
    const file = await deck(' bandRow="1" firstRow="1"');
    rowsPut(file, 2, LINE, (l) => [l.replace(" · table style", " · no header row marked · table style")]);
    await saved(file);
    expect(table(file)[0]).toBe('<a:tblPr bandRow="1">');
  });

  it("takes a row under its marked total row, and loses one there", async () => {
    const file = await deck(' firstRow="1" lastRow="1"');
    rowsPut(file, 2, /\} sum \|/u, (l) => [l, "  | mean | 3 | 8 | 11 |"]);
    await saved(file);
    expect(table(file).slice(-2)).toEqual(["sum | 6 | 16 | 22", "mean | 3 | 8 | 11"]);
    rowsPut(file, 2, /\} mean \|/u, () => []);
    await saved(file);
    expect(table(file)).toHaveLength(5);
  });

  it("loses its marked last column, and takes one before its marked first", async () => {
    const file = await deck(' firstCol="1" lastCol="1"');
    rowsPut(file, 2, /^ {2}\| \{/u, (l) => [l.replace(/ \{[a-z0-9]+\} [^|{}]+\|$/u, "")]);
    await saved(file);
    expect(table(file).slice(1)).toEqual(["lift | may | june", "north mast | 4 | 7", "tail winch | 2 | 9", "sum | 6 | 16"]);
    let k = 0;
    rowsPut(file, 2, /^ {2}\| \{/u, (l) => [l.replace(/^ {2}\|/u, `  | ${["no", "1", "2", "3"][k++] ?? ""} |`)]);
    await saved(file);
    expect(table(file).slice(1)).toEqual(["no | lift | may | june", "1 | north mast | 4 | 7", "2 | tail winch | 2 | 9", "3 | sum | 6 | 16"]);
  });
});
