// A save writes what the folder asks however many places of the file it touches: one table's line that sets the look
// of every cell of a long table, or the lines of several tables at once, goes in with one save, and one ao undo takes
// it back. Past a thousand places the save refused the line and said to save in parts, which one line has not. A deck's
// save takes as many changes.
import { readdirSync, readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, removeCopies } from "./testing/files.ts";
import { newDeck, slideXml } from "./testing/new-deck.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const para = (text: string): string => `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>`;
const cell = (text: string): string =>
  `<w:tc><w:tcPr><w:tcW w:w="1800" w:type="dxa"/></w:tcPr>${para(text)}</w:tc>`;

/** A seed store's list: a header row and `n` rows of five cells. */
function list(n: number, name: string): string {
  const rows = [
    ["No.", "Seed", "Jars", "Trays", "Sacks"],
    ...Array.from({ length: n }, (_, k) => [`${k + 1}`, `${name} ${k + 1}`, "9", "6", "3"]),
  ];
  return `<w:tbl><w:tblPr><w:tblW w:w="9000" w:type="dxa"/></w:tblPr><w:tblGrid>${'<w:gridCol w:w="1800"/>'.repeat(5)}</w:tblGrid>${rows
    .map((r) => `<w:tr>${r.map(cell).join("")}</w:tr>`)
    .join("")}</w:tbl>`;
}

/** Each table's line with these look words put first, and the save's answer. */
async function asked(file: string, words: string, ...flags: string[]) {
  expect((await runAo(["open", file], {})).exit).toBe(0);
  editBody(file, (ls) =>
    ls.map((l) => l.replace(/^(\{\w+\} )(?:\[([^\]]*)\] )?(?=⟦table)/u, `$1[${words} · $2] `)),
  );
  return runAo(["save", file, ...flags], {});
}

const count = (xml: string, what: RegExp): number => [...xml.matchAll(what)].length;

describe("a save of more than a thousand places", () => {
  it.each([[[]], [["--track"]]])("writes one long table's line, %j", async (flags) => {
    const file = wordFile("Seeds.docx", `${para("Seed store")}${list(210, "Barley")}${para("Counted.")}`);
    const before = readFileSync(file);
    const { exit, text } = await asked(file, "cells 2 pt after", ...flags);
    expect(text).not.toContain("too large");
    expect(exit, text).toBe(0);
    expect(count(mainXml(file), /<w:spacing [^>]*w:after="40"/gu)).toBe(211 * 5);
    // One save, one undo.
    expect((await runAo(["undo", file], {})).exit).toBe(0);
    expect(readFileSync(file).equals(before)).toBe(true);
  });

  it("writes a word of a paragraph of 30,000 letters, and a new one as long", async () => {
    const file = wordFile("Seeds.docx", para("Sow the barley in rows. ".repeat(1300)));
    expect((await runAo(["open", file], {})).exit).toBe(0);
    const long = "Water the clover at dusk. ".repeat(1200).trim();
    editBody(file, (ls) =>
      ls.flatMap((l) =>
        l.endsWith("⟦end of the document⟧")
          ? [long, l]
          : [/^\{\w+\} /u.test(l) ? l.replace("barley", "millet") : l],
      ),
    );
    const { exit, text } = await runAo(["save", file], {});
    expect(text).not.toContain("too large");
    expect(exit, text).toBe(0);
    const xml = mainXml(file);
    expect([count(xml, /millet/gu), count(xml, /barley/gu), count(xml, /clover/gu)]).toEqual([
      1, 1299, 1200,
    ]);
  });

  it("writes the lines of six tables", async () => {
    const names = ["Barley", "Clover", "Fennel", "Millet", "Radish", "Vetch"];
    const file = wordFile(
      "Seeds.docx",
      names.map((n) => `${para(n)}${list(35, n)}`).join("") + para("Counted."),
    );
    const { exit, text } = await asked(file, "header row · rows not split · kept on one page");
    expect(text).not.toContain("Not written");
    expect(exit, text).toBe(0);
    expect(count(mainXml(file), /<w:tblHeader\/>/gu)).toBe(6);
    expect(count(mainXml(file), /<w:cantSplit\/>/gu)).toBe(6 * 36);
  });
});

describe("a deck's save of more than a thousand places", () => {
  it("writes every cell of its tables", async () => {
    const row = (s: number, r: number, word: string): string =>
      `  | ${Array.from({ length: 10 }, (_, c) => `${word} ${s}.${r}.${c}`).join(" | ")} |`;
    const slide = (s: number): string =>
      [
        '# slide · layout "Title and Content"',
        `title: Bed ${s}`,
        "table:",
        ...Array.from({ length: 11 }, (_, r) => row(s, r, "leek")),
      ].join("\n");
    const { file, saved } = await newDeck(...Array.from({ length: 10 }, (_, s) => slide(s)));
    expect(saved).not.toContain("Not written");
    const dir = join(`${file}.ao`, "slides");
    for (const f of readdirSync(dir)) {
      const path = join(dir, f);
      const lines = readFileSync(path, "utf8").split("\n");
      const now = lines.map((l) => (l.trim().startsWith("|") ? l.replaceAll("leek ", "beet ") : l));
      writeFileSync(path, now.join("\n"));
    }
    const { exit, text } = await runAo(["save", file], {});
    expect(text).not.toContain("Not written");
    expect(exit, text).toBe(0);
    const cells = Array.from({ length: 10 }, (_, s) => slideXml(file, s + 2)).join("");
    expect([count(cells, />beet \d/gu), count(cells, />leek \d/gu)]).toEqual([1100, 0]);
  });
});
