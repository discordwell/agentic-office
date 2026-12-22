// A line that holds another line's anchor in its words, where one line ran into the next, holds both lines: the save
// neither writes the second's anchor and tags into the first as words nor deletes the second, and it names the line.
// A row's line joined to the row above, and a note's to the note above, are held so too.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, removeCopies } from "./testing/files.ts";
import { mainXml, wordFile } from "./testing/word.ts";
import { noteRef, partText, wordMadeFile } from "./testing/word-notes.ts";

afterEach(removeCopies);

const para = (t: string): string => `<w:p><w:r><w:t>${t}</w:t></w:r></w:p>`;
/** Each paragraph's words, in order. */
const paragraphs = (file: string): string[] =>
  mainXml(file)
    .split("</w:p>")
    .map((p) => [...p.matchAll(/<w:t(?: [^>]*)?>([^<]*)<\/w:t>/gu)].map((m) => m[1]).join(""))
    .filter((t) => t !== "");

describe("a line that ran into the next", () => {
  it("is held with the anchor it holds, both paragraphs stay, and no anchor is written as words", async () => {
    const file = wordFile(
      "Services.docx",
      `${para("Tree work by quote.")}${para("Aeration in September.")}${para("Storm cleanup.")}`,
    );
    await runAo(["open", file], {});
    editBody(file, (ls) => {
      const at = ls.findIndex((l) => l.includes("Tree work"));
      const next = ls[at + 1] ?? "";
      return ls.flatMap((l, k) => (k === at ? [`${l}${next}`] : k === at + 1 ? [] : [l]));
    });
    const saved = await runAo(["save", file], {});
    expect(saved.exit).toBe(1);
    expect(saved.text).toContain("stands inside this line's words");
    expect(paragraphs(file)).toEqual([
      "Tree work by quote.",
      "Aeration in September.",
      "Storm cleanup.",
    ]);
  });

  const cell = (...texts: string[]): string =>
    `<w:tc><w:tcPr><w:tcW w:w="4500" w:type="dxa"/></w:tcPr>${texts.map(para).join("")}</w:tc>`;
  const table = `<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="4500"/><w:gridCol w:w="4500"/></w:tblGrid><w:tr>${cell("Attic", "Mind the step.")}${cell("Brass")}</w:tr></w:tbl>`;

  it("holds a cell's paragraph too, whose anchor stands after a marker, and says how to write the line", async () => {
    const file = wordFile("Hall.docx", `${para("Tree work by quote.")}${table}${para("Lock up.")}`);
    await runAo(["open", file], {});
    let part = "";
    editBody(file, (ls) =>
      ls.flatMap((l) => {
        part = / ¶ (\{\w+\} Mind the step\.)/u.exec(l)?.[1] ?? part;
        return l.includes("Lock up.")
          ? [`- ${part}`, l.replace("Lock up.", "Lock the doors.")]
          : [l.replace(` ¶ ${part}`, "")];
      }),
    );
    const saved = await runAo(["save", file], {});
    expect(saved.exit).toBe(1);
    expect(paragraphs(file)).toEqual([
      "Tree work by quote.",
      "Attic",
      "Mind the step.",
      "Brass",
      "Lock the doors.",
    ]);
    expect(saved.text).toMatch(/\{\w{6}\} stands after this line's -, and an anchor starts its line\./u);
    expect(saved.text).toMatch(/write instead: \{\w{6}\} - Mind the step\./u);
  });

  it("holds a table's row whose line was joined to the row above with a space", async () => {
    const row = (...cells: string[]): string => `<w:tr>${cells.map((c) => cell(c)).join("")}</w:tr>`;
    const rows = table.replace(/<w:tr>.*<\/w:tr>/u, row("Room", "Key") + row("Attic", "Brass") + row("Cellar", "Iron"));
    const file = wordFile("Keys.docx", `${rows}${para("Lock up.")}`);
    await runAo(["open", file], {});
    editBody(file, (ls) => {
      const at = ls.findIndex((l) => l.includes("| Attic |"));
      return ls.toSpliced(at - 1, 2, `${ls[at - 1] ?? ""} ${ls[at] ?? ""}`);
    });
    const saved = await runAo(["save", file], {});
    expect(saved.exit).toBe(1);
    expect(paragraphs(file)).toEqual(["Room", "Key", "Attic", "Brass", "Cellar", "Iron", "Lock up."]);
  });

  it.each([
    ["ran into the one above", (notes: string) => notes.replace(/\n(?=\{\w+\} \[\^2\])/u, "")],
    ["lost the start of its mark", (notes: string) => notes.replace("[^2]", "2]")],
  ])("holds a note whose line in notes.md %s, and its mark", async (_, broken) => {
    const at = (words: string, n: number): string => `<w:p><w:r><w:t>${words}</w:t></w:r>${noteRef("footnote", n)}</w:p>`;
    const file = wordMadeFile("Keys.docx", at("The attic key is brass.", 1) + at("The cellar key is iron.", 2), {
      footnotes: ["Cut in May.", "Cut in June."],
    });
    await runAo(["open", file], {});
    const list = join(`${file}.ao`, "notes.md");
    writeFileSync(list, broken(readFileSync(list, "utf8")));
    const saved = await runAo(["save", file], {});
    expect(saved.exit).toBe(1);
    expect(mainXml(file).match(/<w:footnoteReference /gu)).toHaveLength(2);
    expect(partText(file, "word/footnotes.xml")).toContain("Cut in June.");
  });
});
