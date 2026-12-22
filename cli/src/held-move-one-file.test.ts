// A heading and its table moved from one body file to another, in a save that refuses a line beside them, are held,
// cut and pasted alike: the folder keeps the move as the agent wrote it, the table's lines in the file it went to and
// out of the one it left, so its anchors stand in one file, and the save after the refused line's fix writes it.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyFiles, removeCopies } from "./testing/files.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const heading = (text: string): string =>
  `<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>${text}</w:t></w:r></w:p>`;
const para = (text: string): string =>
  `<w:p><w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;
const cell = (text: string): string =>
  `<w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>${text}</w:t></w:r></w:p></w:tc>`;
const TABLE = `<w:tbl><w:tblPr><w:tblStyle w:val="TableGrid"/><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid><w:tr>${cell("Punt")}${cell("Flat bottom")}</w:tr><w:tr>${cell("Skiff")}${cell("Lapstrake")}</w:tr></w:tbl>`;
const words = (k: number): string =>
  `Entry ${k} of the log says which boat went out on the morning tide, and who took the tiller.`;
/** Two parts of 80 paragraphs each, past one body file's size, the second ending with a heading and its table. */
const body = [1, 2]
  .map((s) =>
    [
      heading(`Part ${s}`),
      ...[...Array(80).keys()].map((k) => para(words(s * 100 + k))),
      ...(s === 2 ? [heading("Hire list"), TABLE, para("Last words.")] : []),
    ].join(""),
  )
  .join("");

/** The body files whose lines start with `anchor`. */
const holding = (file: string, anchor: string): string[] =>
  bodyFiles(file).filter((f) =>
    readFileSync(join(`${file}.ao`, f), "utf8")
      .split("\n")
      .some((l) => l.startsWith(`${anchor} `)),
  );

it("keeps a held move of a table in the file it went to only, and the next save writes it", async () => {
  const file = wordFile("Tide log.docx", body);
  expect((await runAo(["open", file], {})).exit).toBe(0);
  const files = bodyFiles(file);
  expect(files.length).toBeGreaterThan(1);
  const [first, last] = [join(`${file}.ao`, files[0] ?? ""), join(`${file}.ao`, files.at(-1) ?? "")];
  const lines = readFileSync(last, "utf8").split("\n");
  const at = lines.findIndex((l) => l.includes("# Hire list"));
  expect(at).toBeGreaterThan(0);
  const cut = lines.splice(at, 4);
  const anchor = /^\{[0-9a-z]{6}\}/u.exec(cut[1] ?? "")?.[0] ?? "";
  expect(cut[1]).toContain("⟦table");
  writeFileSync(last, lines.join("\n"));
  const pasted = [...cut, "| Coracle | Round frame |", "⟦page break⟧"];
  const rest = readFileSync(first, "utf8").replace("Entry 100 of the log", "Entry 100 of the day's log");
  writeFileSync(first, `${pasted.join("\n")}\n${rest}`);
  const held = await runAo(["save", file], {});
  expect(held.text).toContain("⟦page break⟧ is not in the document here");
  expect(holding(file, anchor)).toEqual([files[0]]);
  expect(held.text).toContain(`of ${files.at(-1)} you took out, left out of your files until`);
  writeFileSync(
    first,
    readFileSync(first, "utf8")
      .split("\n")
      .filter((l) => l !== "⟦page break⟧")
      .join("\n"),
  );
  const saved = await runAo(["save", file], {});
  expect(saved.exit, saved.text).toBe(0);
  expect(saved.text).not.toContain("stands on");
});

it("holds a table moved under a new line that is refused, and the next save writes both", async () => {
  const file = wordFile("Tide log.docx", body);
  expect((await runAo(["open", file], {})).exit).toBe(0);
  const files = bodyFiles(file);
  const [first, last] = [join(`${file}.ao`, files[0] ?? ""), join(`${file}.ao`, files.at(-1) ?? "")];
  const lines = readFileSync(last, "utf8").split("\n");
  const cut = lines.splice(lines.findIndex((l) => l.includes("⟦table")), 3);
  const anchor = cut[0]?.slice(0, 8) ?? "";
  writeFileSync(last, lines.join("\n"));
  const rest = readFileSync(first, "utf8").replace("Entry 100 of the log", "Entry 100 of the first log");
  writeFileSync(first, `[No Such] Ask at the slip.\n${cut.join("\n")}\n${rest}`);
  const held = await runAo(["save", file], {});
  expect(held.text).toContain('no paragraph style "No Such"');
  expect(held.text).toContain('"the log" → "the first log"');
  expect(held.text).toMatch(/they go in with a line named above: \S+ line 2$/mu);
  expect(held.text).toContain(`the 3 lines of ${files.at(-1)} you took out, left out of your files`);
  expect(holding(file, anchor)).toEqual([files[0]]);
  writeFileSync(first, readFileSync(first, "utf8").replace("[No Such] ", ""));
  const saved = await runAo(["save", file], {});
  expect(saved.exit, saved.text).toBe(0);
  expect(saved.text).toContain("line 2: moved the table here from line 83");
  expect(holding(file, anchor)).toEqual([bodyFiles(file)[0]]);
});
