// An edit is never dropped without a word. The page setup of the last section is on the body's last line, wherever
// that line is: where a save took every block out of the last body file, which the folder keeps while another file
// holds a refused line, the line above it was not read, and the save called an edit of it one that needed no change.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyFiles, removeCopies } from "./testing/files.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const heading = (t: string): string =>
  `<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>${t}</w:t></w:r></w:p>`;
const para = (t: string): string => `<w:p><w:r><w:t xml:space="preserve">${t}</w:t></w:r></w:p>`;
const entry = (k: number): string =>
  `Entry ${k} of the log says who scrubbed the slipway that week, with what, and how long the tide gave them.`;
const LOG = [
  heading("Slipway log"),
  ...[...Array(80).keys()].map((k) => para(entry(k))),
  heading("Tides"),
  ...[...Array(80).keys()].map((k) => para(entry(200 + k))),
].join("");

const read = (file: string, path: string): string => readFileSync(join(`${file}.ao`, path), "utf8");
const edit = (file: string, path: string, by: (l: string) => string | null): void =>
  writeFileSync(
    join(`${file}.ao`, path),
    read(file, path)
      .split("\n")
      .flatMap((l) => by(l) ?? [])
      .join("\n"),
  );

/** The log in two files, the second emptied by a save that left a refused line in the first, which is then put right. */
async function lastFileEmpty(): Promise<{ file: string; first: string }> {
  const file = wordFile("Slipway log.docx", LOG);
  await runAo(["open", file], {});
  const [first, second] = bodyFiles(file);
  if (first === undefined || second === undefined) throw new Error("the log is in one file");
  edit(file, first, (l) => (l.includes(entry(3)) ? `${l} ⟦page break⟧` : l));
  edit(file, second, (l) => (l.startsWith("{") ? null : l));
  expect((await runAo(["save", file], {})).exit).toBe(1);
  edit(file, first, (l) => l.replace(" ⟦page break⟧", ""));
  return { file, first };
}

describe("an edit of the body's last line, the last body file empty", () => {
  it("turns the page", async () => {
    const { file } = await lastFileEmpty();
    const holding = bodyFiles(file).filter((p) => read(file, p).includes("⟦end of the document⟧"));
    expect(holding).toHaveLength(1);
    edit(file, holding[0] ?? "", (l) => (l.includes("⟦end of the document⟧") ? l.replace("portrait", "landscape") : l));
    const saved = await runAo(["save", file], {});
    expect(saved.text).toContain("page setup of its section: landscape");
    expect(mainXml(file)).toContain('w:orient="landscape"');
  });
});
