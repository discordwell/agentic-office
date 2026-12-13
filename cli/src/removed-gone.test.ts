// Removed means gone: a sheet or a slide a save deletes leaves none of its words in the saved file, in any part, and
// the receipt says so; a word another sheet or slide shows too stays with it and is not named.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import {
  DEFAULT_LIMITS,
  openPackage,
  packageParts,
  partXml,
  replaceParts,
  savePackage,
} from "@agentic-office/service/core";
import { writeXlsx, XSheet } from "@agentic-office/bench/generator/xlsx";
import { box, writePptx, type GPiece, type GSlide } from "@agentic-office/bench/generator/pptx";
import type { PartName } from "@agentic-office/types";
import { runAo } from "./cli.ts";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };

/** Every part of the saved file that holds `words`. */
function holding(file: string, words: readonly string[]): string[] {
  const o = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, [
    "spreadsheet",
    "presentation",
  ]);
  if (!o.ok) throw new Error("the file does not open");
  return packageParts(o.doc).flatMap((p) => {
    const x = partXml(o.doc, p.name);
    const text = x?.ok === true ? x.xml.text : "";
    return words.filter((w) => text.includes(w)).map((w) => `${w} in ${p.name}`);
  });
}

const APP = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties" xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes"><HeadingPairs><vt:vector size="4" baseType="variant"><vt:variant><vt:lpstr>Worksheets</vt:lpstr></vt:variant><vt:variant><vt:i4>2</vt:i4></vt:variant><vt:variant><vt:lpstr>Named Ranges</vt:lpstr></vt:variant><vt:variant><vt:i4>1</vt:i4></vt:variant></vt:vector></HeadingPairs><TitlesOfParts><vt:vector size="3" baseType="lpstr"><vt:lpstr>Grant</vt:lpstr><vt:lpstr>Our costs</vt:lpstr><vt:lpstr>'Our costs'!Print_Area</vt:lpstr></vt:vector></TitlesOfParts></Properties>`;

/**
 * Sheets "Grant" (what goes to the funder) and "Our costs" (private: two lines, a note, a print area), with app.xml as
 * Excel writes it, naming both sheets and the print area.
 */
function funds(): Uint8Array {
  const grant = new XSheet("Grant");
  grant.line(1, 1, [{ v: "Item" }, { v: "Ask" }]);
  grant.line(2, 1, [{ v: "Tutors" }, { v: 9000 }]);
  const costs = new XSheet("Our costs");
  costs.line(1, 1, [{ v: "Item" }, { v: "Cost" }]);
  costs.line(2, 1, [{ v: "Lantern levy" }, { v: 4321 }]);
  costs.line(3, 1, [{ v: "Beacon fund gap" }, { v: 1750 }]);
  costs.notes.push({ ref: "A2", author: "Treasurer", text: "Board only, never send" });
  const bytes = writeXlsx({
    title: "Funds",
    sheets: [grant, costs],
    names: [{ name: "_xlnm.Print_Area", formula: "'Our costs'!$A$1:$B$3", local: 1 }],
    date1904: false,
  });
  const o = openPackage(bytes, DEFAULT_LIMITS, ["spreadsheet"]);
  if (!o.ok) throw new Error("the workbook does not open");
  const r = replaceParts(o.doc, [{ part: "/docProps/app.xml" as PartName, text: APP }]);
  if (!r.ok) throw new Error("app.xml was not replaced");
  return savePackage(r.doc);
}

const PRIVATE = ["Lantern levy", "Beacon fund gap", "Board only, never send", "Our costs"];

describe("a sheet a save deletes", () => {
  it("leaves none of its words, its name or its note in any part, and the receipt says so", async () => {
    const file = written("Funds.xlsx", funds());
    await runAo(["open", file], NO_RENDERER);
    const book = join(`${file}.ao`, "book.md");
    writeFileSync(
      book,
      readFileSync(book, "utf8")
        .split("\n")
        .filter((l) => !/^\d+\. Our costs\b/u.test(l))
        .join("\n"),
    );
    const save = await runAo(["save", file], NO_RENDERER);
    expect({
      held: holding(file, PRIVATE),
      said: save.text.includes("Text of the deleted sheet Our costs still in the saved file: none"),
    }).toEqual({ held: [], said: true });
  });
});

const text = (name: string, y: number, words: string): GPiece => ({
  kind: "shape",
  name,
  textBox: true,
  box: box(0.8, y, 10, 1),
  body: { paras: [{ runs: [{ text: words, size: 20 }] }] },
});
const titled = (words: string, body: string, notes?: string[]): GSlide => ({
  layout: "Title Only",
  pieces: [
    {
      kind: "shape",
      name: "Title 1",
      ph: { type: "title", idx: 0 },
      body: { paras: [{ runs: [{ text: words }] }] },
    },
    text("Body 2", 2, body),
    text("Footer words 3", 6.5, "Orchard cooperative"),
  ],
  ...(notes === undefined ? {} : { notes }),
});

/** Three slides; the second is private: its title, words and speaker notes. Every slide carries one footer line. */
const harvest = (): Uint8Array =>
  writePptx({
    title: "Harvest",
    theme: {
      name: "Office",
      colors: {
        dk1: "000000",
        lt1: "FFFFFF",
        dk2: "44546A",
        lt2: "E7E6E6",
        accent1: "4472C4",
        accent2: "ED7D31",
        accent3: "A5A5A5",
        accent4: "FFC000",
        accent5: "5B9BD5",
        accent6: "70AD47",
        hlink: "0563C1",
        folHlink: "954F72",
      },
      major: "Calibri Light",
      minor: "Calibri",
    },
    sectionTitleSize: 40,
    slides: [
      titled("Harvest review", "Apples picked on time"),
      titled("Grower margins", "Margin held at thirty one percent", [
        "Never show the buyer this page",
      ]),
      titled("Next steps", "Press the cider in March"),
    ],
    charts: [],
    media: [],
  });

describe("a slide a save deletes", () => {
  it("leaves none of its words or notes in any part, and the receipt says so", async () => {
    const file = written("Harvest.pptx", harvest());
    await ao("open", file);
    rmSync(slidePath(file, 2));
    const save = await ao("save", file);
    expect({
      held: holding(file, [
        "Grower margins",
        "Margin held at thirty one percent",
        "Never show the buyer this page",
      ]),
      said: save.text.includes("Text of the deleted slide 2 still in the saved file: none"),
      footer: holding(file, ["Orchard cooperative"]).length > 0,
    }).toEqual({ held: [], said: true, footer: true });
  });
});
