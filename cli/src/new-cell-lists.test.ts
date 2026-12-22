// New rows whose cells hold list items save in any number, in a file with no list yet as in one with a list, directly
// and tracked: a cell's items are a list. The table's bulleted items share one list; a numbered item goes on from the
// item before it where its number follows on, and a number that starts again starts a list of its own.
import { rmSync } from "node:fs";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies, written } from "./testing/files.ts";
import { mainXml } from "./testing/word.ts";

afterEach(removeCopies);

/** A new Word file whose body.md holds `lines` above its end line, saved; the save's answer. */
async function savedNew(lines: readonly string[], track: boolean) {
  const file = written("Garden plan.docx", new Uint8Array());
  rmSync(file);
  expect((await runAo(["new", file], {})).exit).toBe(0);
  editBody(file, (ls) => [...lines, ...ls.filter((l) => l.includes("⟦end of the document⟧"))]);
  const out = await runAo(["save", file, ...(track ? ["--track"] : [])], {});
  return { file, out };
}

/** Each table paragraph's words and the list (numId) it is an item of, "" for none. */
function cellItems(file: string): { readonly words: string; readonly list: string }[] {
  const tables = [...mainXml(file).matchAll(/<w:tbl>[\s\S]*?<\/w:tbl>/gu)].map((m) => m[0]);
  return tables.flatMap((t) =>
    [...t.matchAll(/<w:p[ >][\s\S]*?<\/w:p>/gu)].map((m) => ({
      words: [...m[0].matchAll(/<w:t(?: [^>]*)?>([^<]*)</gu)].map((w) => w[1]).join(""),
      list: /<w:numId w:val="(\d+)"\/>/u.exec(m[0])?.[1] ?? "",
    })),
  );
}

const listOf = (file: string, words: string): string =>
  cellItems(file).find((p) => p.words === words)?.list ?? "missing";

/** The row lines read back, anchors and shown labels taken off. */
const rowsRead = (file: string): string[] =>
  bodyLines(file)
    .filter((l) => /^\{[0-9a-z]{6}\} \|/u.test(l))
    .map((l) => l.replace(/\{[0-9a-z]{6}\} /gu, "").replace(/⟨[^⟩]*⟩ /gu, ""));

describe("new rows whose cells hold list items", () => {
  for (const track of [false, true]) {
    const how = track ? ", tracked" : "";

    it(`three rows of one bulleted item, in a file with no list, are one list${how}`, async () => {
      const rows = ["| - Ferns |", "| - Moss |", "| - Reeds |"];
      const { file, out } = await savedNew(rows, track);
      expect(out.text).not.toMatch(/Not saved|is no list item/u);
      expect(out.exit).toBe(0);
      const lists = ["Ferns", "Moss", "Reeds"].map((w) => listOf(file, w));
      expect(lists[0]).toMatch(/^\d+$/u);
      expect(lists).toEqual([lists[0], lists[0], lists[0]]);
      expect(rowsRead(file)).toEqual(rows);
    });

    it(`three rows of two columns under a line share one bulleted list${how}`, async () => {
      const rows = [
        "| - Ferns | - Helechos |",
        "| - Moss | - Musgo |",
        "| - Reeds | - Juncos |",
      ];
      const { file, out } = await savedNew(["Plants.", ...rows], track);
      expect(out.text).not.toMatch(/Not saved|is no list item/u);
      expect(out.exit).toBe(0);
      const words = ["Ferns", "Helechos", "Moss", "Musgo", "Reeds", "Juncos"];
      const lists = words.map((w) => listOf(file, w));
      expect(lists[0]).toMatch(/^\d+$/u);
      expect(new Set(lists).size).toBe(1);
      expect(rowsRead(file)).toEqual(rows);
    });

    it(`a cell of three bulleted items is one list${how}`, async () => {
      const { file, out } = await savedNew(["| - Sow ¶ - Water ¶ - Pick |"], track);
      expect(out.text).not.toMatch(/Not saved|is no list item/u);
      expect(out.exit).toBe(0);
      const lists = ["Sow", "Water", "Pick"].map((w) => listOf(file, w));
      expect(lists[0]).toMatch(/^\d+$/u);
      expect(new Set(lists).size).toBe(1);
    });

    it(`numbered items going on down a column are one list, numbered 1 to 3${how}`, async () => {
      const { file, out } = await savedNew(["| - 1. Dig |", "| - 2. Sow |", "| - 3. Water |"], track);
      expect(out.text).not.toMatch(/Not saved|is no list item/u);
      expect(out.exit).toBe(0);
      const lists = ["Dig", "Sow", "Water"].map((w) => listOf(file, w));
      expect(lists[0]).toMatch(/^\d+$/u);
      expect(new Set(lists).size).toBe(1);
      const shown = bodyLines(file).filter((l) => /^\{[0-9a-z]{6}\} \|/u.test(l));
      expect(shown.map((l) => /⟨([^⟩]*)⟩/u.exec(l)?.[1])).toEqual(["1.", "2.", "3."]);
    });
  }

  it("three bulleted items written into a cell the file has are one list", async () => {
    const { file } = await savedNew(["Jobs.", "| Season | Notes |", "| Spring | Early |"], false);
    editBody(file, (ls) =>
      ls.map((l) => l.replace("| Spring |", "| Spring ¶ - Dig ¶ - Sow ¶ - Water |")),
    );
    const out = await runAo(["save", file], {});
    expect(out.text).not.toMatch(/Not saved|is no list item/u);
    expect(out.exit).toBe(0);
    const lists = ["Dig", "Sow", "Water"].map((w) => listOf(file, w));
    expect(lists[0]).toMatch(/^\d+$/u);
    expect(new Set(lists).size).toBe(1);
  });

  it("numbered items that start again in each cell are a list per cell", async () => {
    const rows = [
      "| 1. Dig ¶ 2. Sow | 1. Cavar ¶ 2. Sembrar |",
      "| - 1. Water | - 1. Regar |",
    ];
    const { file, out } = await savedNew(rows, false);
    expect(out.exit).toBe(0);
    const lists = ["Dig", "Sow", "Cavar", "Sembrar", "Water", "Regar"].map((w) => listOf(file, w));
    for (const l of lists) expect(l).toMatch(/^\d+$/u);
    expect(lists[0]).toBe(lists[1]);
    expect(lists[2]).toBe(lists[3]);
    expect(new Set([lists[0], lists[2], lists[4], lists[5]]).size).toBe(4);
  });
});
