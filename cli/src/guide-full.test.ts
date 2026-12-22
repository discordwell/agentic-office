// The full form of a folder's guide, asked for by --guide full: today's whole guide, then an example on the file in
// hand, one step at a time, and what to check. Each edit of the example is taken from the guide as it stands there,
// written into the folder where its line says, and saved: a save writes every one, so an agent that copies a form gets
// it right.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { generatedDeck } from "./testing/decks.ts";
import { copied, removeCopies, written } from "./testing/files.ts";
import { pdfBytes, stream } from "./testing/pdf-bytes.ts";
import { letterPage } from "./testing/pdf-written.ts";

afterEach(removeCopies);

/** The most characters the full form has over the whole guide. */
const MORE = 2_500;

const at = (file: string, path: string): string => join(`${file}.ao`, path);
const read = (file: string, path = "README.md"): string => readFileSync(at(file, path), "utf8");

async function ran(...args: string[]): Promise<string> {
  const out = await runAo(args, {});
  expect(out.text).not.toMatch(/^Not (?:saved|written)/mu);
  expect(out.exit).toBe(0);
  return out.text;
}

async function made(name: string, ...args: string[]): Promise<string> {
  const file = written(name, new Uint8Array());
  rmSync(file);
  await ran("new", file, ...args);
  return file;
}
async function closed(file: string): Promise<string> {
  await ran("save", file, "--close");
  return file;
}

async function report(): Promise<string> {
  const file = await made("Kiln.docx");
  const end = read(file, "body.md").split("\n").find((l) => l.includes("⟦end of the document⟧"));
  const lines = [
    "# The winter firing",
    "The studio tested four glazes on stoneware tiles, and two held their colour.",
    "- Ash glaze on a white slip",
    "| Glaze | Tiles |",
    "| Ash | 12 |",
    end ?? "",
  ];
  writeFileSync(at(file, "body.md"), `${lines.join("\n")}\n`);
  return closed(file);
}
async function tableAlone(): Promise<string> {
  const file = await made("Tiles.docx");
  writeFileSync(at(file, "body.md"), `| Glaze | Tiles |\n| Ash | 12 |\n${read(file, "body.md")}`);
  return closed(file);
}
async function talk(): Promise<string> {
  const file = await made("Kiln.pptx");
  const lines = [
    '# slide · layout "Title and Content"',
    "title: Two of four glazes held their colour",
    "content:",
    "  • Ash cracked on one tile of twelve",
    "    • Near the door of the kiln",
    "  • Iron cracked on none of its tiles",
  ];
  writeFileSync(at(file, "slides/02a.md"), `${lines.join("\n")}\n`);
  return closed(file);
}
function tiles(total: boolean): string {
  const s = new XSheet("Winter: tiles");
  const rows = [
    ["Glaze", "Shelf", "Tiles"],
    ["Ash", "Top", 12],
    ["Iron", "Middle", 14],
    ["Tin", "Low", 10],
  ];
  for (const [k, row] of rows.entries()) s.line(k + 1, 1, row.map((v) => ({ v })));
  if (total) s.line(5, 1, [{ v: "Total" }, null, { f: "SUM(C2:C4)", v: 36 }]);
  return bookFile("Tiles.xlsx", [s]);
}
function words(): string {
  const s = new XSheet("Shelves");
  for (const [k, v] of ["Top", "Middle", "Low"].entries()) s.line(k + 1, 1, [{ v }]);
  return bookFile("Shelves.xlsx", [s]);
}

/** A page that prints a name's line and a box, each a field of its form. */
const slip = (): string =>
  written(
    "Slip.pdf",
    pdfBytes([
      "<< /Type /Catalog /Pages 2 0 R /AcroForm << /Fields [6 0 R 7 0 R] /DR << /Font << /Helv 5 0 R >> >> /DA (/Helv 10 Tf 0 g) >> >>",
      "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
      "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 4 0 R /Resources << /Font << /F1 5 0 R >> >> /Annots [6 0 R 7 0 R] >>",
      stream(
        "",
        "BT /F1 10 Tf 72 740 Td (The kiln is lent for one week at a time.) Tj ET BT /F1 10 Tf 72 699 Td (Name) Tj ET BT /F1 10 Tf 72 669 Td (Shelf needed) Tj ET",
      ),
      "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>",
      "<< /Type /Annot /Subtype /Widget /P 3 0 R /FT /Tx /T (Name) /Rect [140 694 400 710] >>",
      "<< /Type /Annot /Subtype /Widget /P 3 0 R /FT /Btn /T (Shelf) /V /Off /Rect [140 667 150 677] /AS /Off /AP << /N << /Yes 8 0 R /Off 9 0 R >> >> >>",
      stream("/Type /XObject /Subtype /Form /BBox [0 0 10 10]", "0 0 10 10 re f"),
      stream("/Type /XObject /Subtype /Form /BBox [0 0 10 10]", ""),
    ]),
  );
const letter = (): string =>
  written("Kiln.pdf", letterPage(["0 g BT /F1 10 Tf 72 700 Td (The kiln cools overnight.) Tj ET"]));

interface Edit {
  readonly says: string;
  readonly lines: string;
}
const example = (guide: string): Edit[] =>
  [...guide.matchAll(/^(.+):\n```\n([\s\S]*?)\n```$/gmu)].map((m) => ({
    says: m[1] ?? "",
    lines: m[2] ?? "",
  }));

const NAMED = /(?:^|[ `])((?:sheets|slides|body)\/.+?\.md|[a-z-]+\.md)(?=$|[ ,])/u;
const anchorOf = (line: string): string => /^ *(\{[0-9a-z]{6}\})/u.exec(line)?.[1] ?? "";

/** Each edit written where its line says, as an agent would, and saved: what each save said. */
async function saved(file: string, edits: readonly Edit[]): Promise<string[]> {
  const out: string[] = [];
  let [path, after] = ["", ""];
  for (const e of edits) {
    path = NAMED.exec(e.says)?.[1] ?? path;
    const put = (text: string): void => writeFileSync(at(file, path), text);
    const anchor = anchorOf(e.lines);
    if (/new file/u.test(e.says)) {
      put(`${e.lines}\n`);
      out.push(await ran("save", file));
      continue;
    }
    const line = read(file, path);
    if (/ (?:reads|has this [a-z ]+)$/u.test(e.says)) {
      expect(line.split("\n")).toContain(e.lines);
      continue;
    }
    if (anchor !== "") {
      after = anchor;
      put(line.split("\n").map((l) => (anchorOf(l) === anchor ? e.lines : l)).join("\n"));
    } else if (/on the line after it/u.test(e.says))
      put(line.split("\n").flatMap((l) => (anchorOf(l) === after ? [l, e.lines] : [l])).join("\n"));
    else if (/above its ⟦end of the document⟧/u.test(e.says))
      put(line.replace(/^.*⟦end of the document⟧$/mu, (end) => `${e.lines}\n${end}`));
    else if (/under `## /u.test(e.says)) {
      const head = /`(## .+)`/u.exec(e.says)?.[1] ?? "";
      expect(line.split("\n")).toContain(head);
      put(line.split("\n").flatMap((l) => (l === head ? [l, e.lines] : [l])).join("\n"));
    } else put(`${line.trimEnd()}\n${e.lines}\n`);
    out.push(await ran("save", file));
  }
  return out;
}

type Case = readonly [name: string, make: () => Promise<string> | string, edits: number];
const CASES: readonly Case[] = [
  ["a Word file with a paragraph of plain words", report, 4],
  ["a new Word file", () => made("New.docx"), 1],
  ["a Word file of a table alone", tableAlone, 1],
  ["a new workbook", () => made("New.xlsx"), 3],
  ["a workbook of a table", () => tiles(false), 3],
  ["a workbook of a table with its total", () => tiles(true), 3],
  ["a workbook of words alone", words, 3],
  [
    "a workbook with an Excel table",
    () => copied(join(import.meta.dirname, "testing/openpyxl-table.xlsx"), "Listed.xlsx"),
    3,
  ],
  ["a new deck", () => made("New.pptx"), 2],
  ["a deck with bullets", talk, 5],
  ["a deck of its own look", () => written("Briefing.pptx", generatedDeck("briefing.6")), 5],
  ["a PDF with a form", slip, 4],
  ["a PDF of a letter", letter, 1],
  ["a PDF of a scan", () => copied(join(import.meta.dirname, "testing/from-pdf/scan.pdf"), "Scan.pdf"), 1],
];

describe.each(CASES)("the full guide of %s", (_, make, edits) => {
  it("is the whole guide, then an example on the file, the steps and the checks", async () => {
    const file = await make();
    await ran("open", file);
    const whole = read(file).trimEnd();
    await ran("close", file);
    expect(await ran("open", file, "--guide", "full")).toContain(read(file).trimEnd());
    const full = read(file);
    expect(full.startsWith(whole)).toBe(true);
    const more = full.slice(whole.length);
    expect(more.length).toBeLessThanOrEqual(MORE);
    expect(more.match(/^## .*$/gmu)).toEqual([
      "## An example on this file, NEW WORDS standing for yours",
      "## One step at a time",
      "## What to read in a save's answer",
      expect.stringMatching(/^## What to check on each (?:page|slide)$/u),
    ]);
    expect(more.match(/^\d\. /gmu)).toHaveLength(5);
    // An example's values are taken as a design (help-values.test.ts): it names no colour, typeface or size.
    expect(more).not.toMatch(/\b[0-9A-F]{6}\b|\b(?:Arial|Georgia|Cambria|Aptos)\b|\d+ pt\b/u);
  });

  it("has an example each of whose edits a save writes", async () => {
    const file = await make();
    await ran("open", file, "--guide", "full");
    const all = example(read(file));
    expect(all).toHaveLength(edits);
    for (const text of await saved(file, all)) {
      expect(text).toMatch(/^Saved /u);
      expect(text).not.toMatch(/now show an error|New ⚑|with no ink/u);
    }
  });
});

it("a slip's example fills its empty field, ticks its box and notes a page's words", async () => {
  const file = slip();
  await ran("open", file, "--guide", "full");
  await saved(file, example(read(file)));
  expect(read(file, "fields.md")).toMatch(/Name: NEW WORDS$/mu);
  expect(read(file, "fields.md")).toMatch(/Shelf needed: checked$/mu);
  expect(read(file, "notes.md")).toContain("NEW WORDS");
});

it("a table that has its total is shown an average in the example, never a second total", async () => {
  const file = tiles(true);
  await ran("open", file, "--guide", "full");
  expect(read(file)).toContain("An average under the numbers of column C");
  expect(read(file)).toContain("C6: =AVERAGE(C2:C4)");
  expect(read(file)).not.toContain("=SUM(C2:C4)");
});
