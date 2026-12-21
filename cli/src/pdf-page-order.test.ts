// page-order.md in a PDF's folder: one line a page in order, with its size and ao's finding, after ao open and after
// ao new. Blank is said only of a page with no words and no ink; a scan is never blank; specks are said as specks; a
// page that says it is left blank shows its words. A page ao new brought in says where it came from.
import { dirname, join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import {
  besides,
  folderLines,
  removeFolders,
  scanDraw,
  scanImage,
  textPdf,
} from "./testing/page-files.ts";

afterEach(removeFolders);

const LINE = /^\{[0-9a-z]{6}\} page (\d+) · (.+)$/u;

/** page-order.md's page lines, each without its anchor; none when the folder has no page-order.md. */
function pageLines(file: string): string[] {
  let lines: string[];
  try {
    lines = folderLines(file, "page-order.md");
  } catch {
    return [];
  }
  return lines.filter((l) => !l.startsWith("#")).map((l) => l.replace(/^\{[0-9a-z]{6}\} /u, ""));
}

// The images are the objects after the font: 4 + 2 × 5 pages, and the next.
const scan = { resources: " /XObject << /Scan 14 0 R >>", draw: scanDraw(612, 792) };
/** Pages of words, a page with nothing on it, a page that says it is left blank, a scan, and a scanned empty page. */
const tamsel = textPdf(
  [
    { lines: ["Tamsel minutes, the first page"] },
    { lines: [] },
    { lines: ["This page is intentionally left blank"] },
    { lines: [], ...scan },
    { lines: [], ...scan, resources: " /XObject << /Scan 15 0 R >>" },
  ],
  "",
  [scanImage(20, 8), scanImage(200, 1)],
);

it("lists each page of an opened PDF with its size and what is on it, and calls only the empty page blank", async () => {
  const f = besides({ "tamsel.pdf": tamsel })["tamsel.pdf"] ?? "";
  expect((await runAo(["open", f], {})).exit).toBe(0);
  const lines = pageLines(f);
  expect(lines).toEqual([
    'page 1 · Letter portrait · 5 words: "Tamsel minutes, the first page"',
    "page 2 · Letter portrait · blank",
    'page 3 · Letter portrait · 6 words: "This page is intentionally left blank"',
    expect.stringMatching(/^page 4 · Letter portrait · no words: a scan, ink on \d+% of it$/u),
    expect.stringMatching(/^page 5 · Letter portrait · no words, almost no ink: a scan, specks on /u),
  ]);
  expect(folderLines(f, "page-order.md").filter((l) => LINE.test(l))).toHaveLength(5);
});

it("says where each page of a new PDF came from, and keeps saying it at the next open", async () => {
  const f = besides({
    "corvine.pdf": textPdf([{ lines: ["Corvine yard"] }, { lines: [] }]),
    "pellam.pdf": textPdf([{ lines: ["Pellam rota"], size: [842, 595] }]),
  });
  const made = join(dirname(f["pellam.pdf"] ?? ""), "drossit.pdf");
  const said = await runAo(["new", made, "--from", f["pellam.pdf"] ?? "", f["corvine.pdf"] ?? ""], {});
  expect(said.exit).toBe(0);
  const listed = [
    'page 1 · A4 landscape · from "pellam.pdf" page 1 · 2 words: "Pellam rota"',
    'page 2 · Letter portrait · from "corvine.pdf" page 1 · 2 words: "Corvine yard"',
    'page 3 · Letter portrait · from "corvine.pdf" page 2 · blank',
  ];
  expect(pageLines(made)).toEqual(listed);
  expect((await runAo(["open", made], {})).exit).toBe(0);
  expect(pageLines(made)).toEqual(listed);
});
