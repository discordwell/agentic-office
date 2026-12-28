// A number LibreOffice draws as ###, wider in the face it has than in the one the file names, is drawn once more in a
// column wide enough, in the copy and never in the file; where that would push a column on to another page the cells
// are named instead. Seen through a stand-in soffice; pdf-numbers-shown.harness.ts runs the real one.
import { readFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { writeXlsx, XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { modelOf } from "@agentic-office/service/folder/xlsx";
import { cannedSoffice, removeCanned } from "./testing/canned-soffice.ts";
import { besides, removeFolders, textPdf } from "./testing/page-files.ts";

afterEach(() => {
  removeFolders();
  removeCanned();
});

/** Two parts, a count and a price each, the price's column, C, 9 digits wide. */
function priced(): Uint8Array {
  const s = new XSheet("Dowels");
  s.line(1, 1, [{ v: "part" }, { v: "count" }, { v: "price" }]);
  s.line(2, 1, [{ v: "spindle" }, { v: 7 }, { v: 45678901 }]);
  s.line(3, 1, [{ v: "cotter" }, { v: 8 }, { v: 12 }]);
  s.cols.push({ min: 1, max: 2, width: 12 }, { min: 3, max: 3, width: 9 });
  return writeXlsx({ title: "Dowels", sheets: [s], names: [], date1904: false });
}

const page = (price: string) => ({
  lines: [],
  draw: [
    ["part", "count", "price"],
    ["spindle", "7", price],
    ["cotter", "8", "12"],
  ]
    .flatMap((row, r) => row.map((t, c) => `BT /F1 11 Tf ${72 + c * 90} ${700 - r * 20} Td (${t}) Tj ET`))
    .join("\n"),
});

async function drawn(answers: readonly Uint8Array[]) {
  const office = cannedSoffice(answers);
  const book = priced();
  const path = besides({ "dowels.xlsx": book })["dowels.xlsx"] ?? "";
  const said = await runAo(["new", join(dirname(path), "dowels.pdf"), "--from", path], office.env);
  expect(said.exit).toBe(0);
  expect(new Uint8Array(readFileSync(path))).toEqual(book);
  const widths = office.sent().map((bytes) => {
    const read = modelOf(bytes);
    if (typeof read === "string") throw new Error(read);
    return [1, 2, 3].map((c) => read.model.sheets[0]?.cols.get(c)?.size);
  });
  return { receipt: said.text.split(".ao/ holds the PDF as text")[0] ?? "", widths };
}

it("draws the column of a number shown as ### wide enough for it, the others as they are, and says so", async () => {
  const r = await drawn([textPdf([page("###")]), textPdf([page("45678901")])]);
  expect(r.widths.length).toBe(2);
  expect(r.widths[0]).toEqual([12, 12, 9]);
  expect(r.widths[1]?.slice(0, 2)).toEqual([12, 12]);
  // Eight digits of a wide face, 0.64 em each at 11 pt, take 56 pt: over ten of the default font's 5.25 pt digits.
  expect(r.widths[1]?.[2]).toBeGreaterThan(10.7);
  expect(r.receipt).toContain('Columns drawn wider than the file sets them, so that their numbers show: C of "Dowels".');
  expect(r.receipt).not.toContain("###");
}, 60_000);

it("names the cell when the wider column would put the sheet on more pages, or shows no number yet", async () => {
  const marks = " /Outlines 8 0 R";
  const outline = (at: number): string[] => [
    `<< /Type /Outlines /First ${at + 1} 0 R /Last ${at + 1} 0 R /Count 1 >>`,
    `<< /Title (Dowels) /Parent ${at} 0 R /A << /S /GoTo /D [3 0 R /XYZ 0 792 0] >> >>`,
  ];
  const one = textPdf([page("###")], " /Outlines 6 0 R", outline(6));
  const two = textPdf([page("45678901"), { lines: ["price"] }], marks, outline(8));
  for (const answers of [[one, two], [one, one]]) {
    const r = await drawn(answers);
    expect(r.widths.length).toBe(2);
    expect(r.receipt).toContain('Drawn as ###, a number wider than its column: C2 of "Dowels".');
    expect(r.receipt).toMatch(/^dowels\.pdf: 1 page/u);
  }
}, 60_000);
