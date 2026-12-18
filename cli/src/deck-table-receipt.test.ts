// A save that deletes rows of a table, renames a header cell and writes cells with anchors the table does not have:
// the receipt names each row deletion written as the file holds it, and each cell with another anchor as not written
// with what to write; a cell with another anchor alone is not written either, never "Nothing to write"; and a cell
// written with no anchor in its row's place takes its words.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { DEFAULT_LIMITS, openPackage, partXml } from "@agentic-office/service/core";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const SLIDE = [
  '# slide · layout "Title and Content"',
  "title: Kites by maker",
  "content:",
  "  | Maker | Kind | Kites |",
  "  | Bryn Talwar | Box | 140 |",
  "  | Maren Fenn | Delta | 95 |",
  "  | Kasim Rowe | Sled | 72 |",
  "  | Neve Allard | Box | 51 |",
  "  | Tobin Hale | Delta | 33 |",
  "  | Total |  | 391 |",
  "",
].join("\n");

async function kites(name: string): Promise<string> {
  const file = written(name, new Uint8Array());
  rmSync(file);
  await ao("new", file);
  writeFileSync(join(`${file}.ao`, "slides/01a.md"), SLIDE);
  if ((await ao("save", file)).exit !== 0) throw new Error("the slide was not added");
  return file;
}

/** Slide 2's file with `edit` applied to its lines. */
function rewrite(file: string, edit: (lines: string[]) => string[]): void {
  const path = slidePath(file, 2);
  writeFileSync(path, edit(readFileSync(path, "utf8").split("\n")).join("\n"));
}

/** The words of slide 2's table, row by row, as the file holds them. */
function rowsOf(file: string): string[] {
  const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["presentation"]);
  if (!opened.ok) throw new Error("the deck does not open");
  const read = partXml(opened.doc, "/ppt/slides/slide2.xml");
  const xml = read?.ok === true ? read.xml.text : "";
  return [...xml.matchAll(/<a:tr\b[\s\S]*?<\/a:tr>/gu)].map((m) =>
    [...m[0].matchAll(/<a:t>([^<]*)<\/a:t>/gu)].map((t) => t[1]).join(" | "),
  );
}

/** The receipt's lines under its "Not written" head. */
const notWritten = (text: string): string[] => {
  const lines = text.split("\n");
  const at = lines.findIndex((l) => l.startsWith("Not written"));
  if (at < 0) return [];
  const end = lines.findIndex((l, k) => k > at && !l.startsWith("- "));
  return lines.slice(at + 1, end < 0 ? undefined : end);
};

it("names row deletions written and cells with another table's anchor not written, in one save", async () => {
  const file = await kites("Kites.pptx");
  rewrite(file, (lines) =>
    lines
      .filter((l) => !/ (Bryn Talwar|Maren Fenn|Total) \|/u.test(l))
      .map((l) => l.replace(/(\{[a-z0-9]+\}) Kind \|/u, "$1 Cost |"))
      .map((l, k) =>
        l.replace(/\| \{[a-z0-9]+\} (Sled|Box|Delta) \|/u, `| {qx0${k}} £${k + 8} |`),
      ),
  );
  const saved = await ao("save", file);
  const not = notWritten(saved.text);
  const folder = readFileSync(slidePath(file, 2), "utf8").split("\n");
  expect({
    head: saved.text.split("\n")[0],
    rowsWritten: ["Bryn Talwar", "Maren Fenn", "Total"].map(
      (m) =>
        saved.text.includes(`row deleted: "${m} |`) && !not.some((l) => l.includes(`"${m} |`)),
    ),
    renamed: /: "Kind" → "Cost"/u.test(saved.text),
    cellsNotWritten: not.filter((l) => /\{qx0\d+\} is no cell of this table/u.test(l)).length,
    file: rowsOf(file).slice(1),
    folderRows: folder
      .filter((l) => l.startsWith("  | "))
      .map((l) => l.replace(/\{[a-z0-9]+\} /gu, "")),
  }).toEqual({
    head: expect.stringMatching(/^Saved Kites\.pptx: 4 changes written, 3 not\./u),
    rowsWritten: [true, true, true],
    renamed: true,
    cellsNotWritten: 3,
    file: ["Kasim Rowe | Sled | 72", "Neve Allard | Box | 51", "Tobin Hale | Delta | 33"],
    folderRows: [
      "  | Maker | Cost | Kites |",
      expect.stringMatching(/^ {2}\| Kasim Rowe \| £\d+ \| 72 \|$/u),
      expect.stringMatching(/^ {2}\| Neve Allard \| £\d+ \| 51 \|$/u),
      expect.stringMatching(/^ {2}\| Tobin Hale \| £\d+ \| 33 \|$/u),
    ],
  });
});

it("names a cell written with another anchor alone as not written", async () => {
  const file = await kites("Kites alone.pptx");
  rewrite(file, (lines) =>
    lines.map((l) => l.replace(/\| \{[a-z0-9]+\} Sled \|/u, "| {qx0001} £9 |")),
  );
  const saved = await ao("save", file);
  expect({
    nothing: /Nothing to write/u.test(saved.text),
    not: notWritten(saved.text).some((l) => /\{qx0001\} is no cell of this table/u.test(l)),
  }).toEqual({ nothing: false, not: true });
});

it("writes a cell's words written with no anchor in its row's place", async () => {
  const file = await kites("Kites unanchored.pptx");
  rewrite(file, (lines) =>
    lines
      .map((l) => l.replace(/\| \{[a-z0-9]+\} Sled \|/u, "| £9 |"))
      .map((l) => l.replace(/^ {2}\| \{[a-z0-9]+\} Tobin Hale \|/u, "  | Tobin Hale-Ruiz |")),
  );
  const saved = await ao("save", file);
  expect({
    exit: saved.exit,
    not: notWritten(saved.text),
    rows: rowsOf(file).filter((r) => /Kasim|Tobin/u.test(r)),
    again: (await ao("save", file)).text,
  }).toEqual({
    exit: 0,
    not: [],
    rows: ["Kasim Rowe | £9 | 72", "Tobin Hale-Ruiz | Delta | 33"],
    again: expect.stringMatching(/Nothing to save/u),
  });
});
