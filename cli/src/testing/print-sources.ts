// Made-up files to draw as PDF pages: a deck of seven slides with speaker notes, its fourth slide hidden; a workbook
// with a wide sheet, a hidden one, an empty one and formulas whose values it does not store; a Word file with
// tracked changes and a comment.
import { readFileSync } from "node:fs";
import { writePptx, type GPiece } from "@agentic-office/bench/generator/pptx";
import { writeXlsx, XSheet } from "@agentic-office/bench/generator/xlsx";
import { withComments, wordFile } from "./word.ts";

const TOPICS = [
  "Tide gauge survey",
  "Where the gauges stand",
  "Cost of new floats",
  "A slide kept back",
  "Repairs by quarter",
  "Who reads the gauges",
  "What we ask the board",
];

const shape = (name: string, type: "title" | "body", idx: number, paras: string[]): GPiece => ({
  kind: "shape",
  name,
  ph: { type, idx },
  body: { paras: paras.map((text) => ({ runs: [{ text }] })) },
});

/** Seven slides, each with its topic as title and "Point one of slide N"…, notes "Notes for slide N", the 4th hidden. */
export const gaugeDeck = (): Uint8Array =>
  writePptx({
    title: "Tide gauges",
    theme: {
      name: "Office",
      colors: {
        dk1: "000000",
        lt1: "FFFFFF",
        dk2: "22304A",
        lt2: "E7E6E6",
        accent1: "1F4E79",
        accent2: "C55A11",
        accent3: "70AD47",
        accent4: "FFC000",
        accent5: "5B9BD5",
        accent6: "A5A5A5",
        hlink: "0563C1",
        folHlink: "954F72",
      },
      major: "Cambria",
      minor: "Calibri",
    },
    sectionTitleSize: 40,
    slides: TOPICS.map((topic, i) => ({
      layout: "Title and Content",
      pieces: [
        shape("Title 1", "title", 0, [topic]),
        shape("Content 2", "body", 1, ["one", "two", "three"].map((k) => `Point ${k} of slide ${i + 1}`)),
      ],
      notes: [`Notes for slide ${i + 1}: start with the east mole.`, "Then take questions."],
      ...(i === 3 ? { hidden: true } : {}),
    })),
    charts: [],
    media: [],
  });

/**
 * Five sheets: "Tally", a small table; "Soundings", 15 columns too wide for a page and 100 rows, its heading row
 * ("Gauge", "Week 1"… and "Last column here") printed atop each page; "Shim", hidden; "Grommets", empty; "Gaskets",
 * whose C2 (an XLOOKUP) and C3 (a SUM) store no value.
 */
export function soundingsBook(): Uint8Array {
  const tally = new XSheet("Tally");
  tally.line(1, 1, [{ v: "Gauge" }, { v: "Floats" }]);
  [3, 5, 2].forEach((n, i) => tally.line(i + 2, 1, [{ v: `Gauge ${i + 1}` }, { v: n }]));
  tally.line(5, 1, [{ v: "All" }, { f: "SUM(B2:B4)", v: 10 }]);
  const wide = new XSheet("Soundings");
  const weeks = Array.from({ length: 13 }, (_, k) => ({ v: `Week ${k + 1}` }));
  wide.line(1, 1, [{ v: "Gauge" }, ...weeks, { v: "Last column here" }]);
  for (let r = 2; r <= 101; r++)
    wide.line(r, 1, [
      { v: `Gauge ${r - 1}` },
      ...weeks.map((_, k) => ({ v: ((r * 37 + k * 11) % 90) / 10 })),
      { v: `end of row ${r - 1}` },
    ]);
  wide.cols.push({ min: 1, max: 1, width: 16 }, { min: 2, max: 14, width: 9 }, { min: 15, max: 15, width: 18 });
  const shim = new XSheet("Shim");
  shim.state = "hidden";
  shim.put(1, 1, { v: "kept back" });
  const gaskets = new XSheet("Gaskets");
  gaskets.line(1, 1, [{ v: "Part" }, { v: "Count" }, { v: "Found" }]);
  gaskets.line(2, 1, [{ v: "spindle" }, { v: 40 }, { f: '_xlfn.XLOOKUP("spindle",A2:A3,B2:B3)' }]);
  gaskets.line(3, 1, [{ v: "cotter" }, { v: 12 }, { f: "SUM(B2:B3)" }]);
  return writeXlsx({
    title: "Soundings",
    sheets: [tally, wide, shim, new XSheet("Grommets"), gaskets],
    names: [{ name: "_xlnm.Print_Titles", formula: "Soundings!$1:$1", local: 1 }],
    date1904: false,
  });
}

const BY = 'w:author="Wenna Thorle" w:date="2026-11-24T10:00:00Z"';
const run = (t: string): string => `<w:r><w:t xml:space="preserve">${t}</w:t></w:r>`;

/**
 * A Word file of four paragraphs whose second holds a tracked deletion, "first light", and insertion, "dusk"; its
 * third paragraph holds a comment, "Say which floats." Written in a folder of its own: removeCopies takes it away.
 */
export function surveyReport(): Uint8Array {
  const file = wordFile(
    "survey.docx",
    [
      `<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr>${run("Float survey")}</w:p>`,
      `<w:p>${run("The floats were checked at ")}<w:del w:id="1" ${BY}><w:r><w:delText xml:space="preserve">first light</w:delText></w:r></w:del><w:ins w:id="2" ${BY}>${run("dusk")}</w:ins>${run(" by two divers.")}</w:p>`,
      `<w:p><w:commentRangeStart w:id="5"/>${run("Three floats need new tethers.")}<w:commentRangeEnd w:id="5"/><w:r><w:commentReference w:id="5"/></w:r></w:p>`,
      `<w:p>${run("The rest can wait a year.")}</w:p>`,
    ].join(""),
  );
  withComments(file, `<w:comment w:id="5" ${BY}><w:p>${run("Say which floats.")}</w:p></w:comment>`);
  return new Uint8Array(readFileSync(file));
}
