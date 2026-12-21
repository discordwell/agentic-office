// ao new on a PDF from a deck, drawn by the real soffice (SOFFICE or the one on the PATH): a handout of N slides a
// sheet on the paper asked or the deck's language gives, each slide's words on its sheet, the hidden slide left out
// and named or taken in when asked; notes pages; the slides one a page; and a deck between PDFs in one list.
import { readFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, beforeAll, expect, it } from "vitest";
import { sofficeOf } from "@agentic-office/host/soffice";
import { runAo } from "./cli.ts";
import { besides, folderLines, pageMd, removeFolders, textPdf } from "./testing/page-files.ts";
import { gaugeDeck } from "./testing/print-sources.ts";

let env: NodeJS.ProcessEnv = {};
beforeAll(() => {
  const real = sofficeOf(process.env);
  if (real === null) throw new Error("the harness needs LibreOffice: set SOFFICE to its soffice");
  env = { PATH: process.env["PATH"] ?? "", SOFFICE: real };
});
afterEach(removeFolders);

const TITLES = [
  "Tide gauge survey",
  "Where the gauges stand",
  "Cost of new floats",
  "A slide kept back",
  "Repairs by quarter",
  "Who reads the gauges",
  "What we ask the board",
];
const sizes = (made: string): string[] =>
  folderLines(made, "page-order.md")
    .filter((l) => l.startsWith("{"))
    .map((l) => l.split(" · ")[1] ?? "");

it("draws a handout of three slides a Letter sheet with lines, each slide on its sheet, the hidden one left out", async () => {
  const f = besides({ "gauges.pptx": gaugeDeck() });
  const deck = f["gauges.pptx"] ?? "";
  const before = readFileSync(deck);
  const made = join(dirname(deck), "handout.pdf");
  const said = await runAo(["new", made, "--from", `${deck} · 3 slides a page, lines for notes`], env);
  expect(said.exit).toBe(0);
  const lines = said.text.split("\n");
  expect(lines[0]).toMatch(
    /^handout\.pdf: 2 pages, Letter portrait: the 6 slides of "gauges\.pptx", 3 to a page, \d+ ruled lines beside each\. gauges\.pptx is as it was\.$/u,
  );
  expect(said.text).toContain('Left out: the hidden slide 4 of "gauges.pptx"');
  expect(said.text).toContain("Paper: Letter, by the deck's language, en-US");
  expect(said.text).toMatch(/Drawn by LibreOffice \d+\.\d+, not PowerPoint/u);
  expect(sizes(made)).toEqual(["Letter portrait", "Letter portrait"]);
  for (const t of TITLES.slice(0, 3)) expect(pageMd(made, 1)).toContain(t);
  for (const t of TITLES.slice(4)) expect(pageMd(made, 2)).toContain(t);
  expect(pageMd(made, 1) + pageMd(made, 2)).not.toContain(TITLES[3]);
  expect(folderLines(made, "page-order.md").join("\n")).toContain('from "gauges.pptx" slides 5-7');
  expect(readFileSync(deck).equals(before)).toBe(true);
});

it("takes the hidden slide in and puts four slides an A4 sheet when asked", async () => {
  const f = besides({ "gauges.pptx": gaugeDeck() });
  const deck = f["gauges.pptx"] ?? "";
  const made = join(dirname(deck), "four.pdf");
  const said = await runAo(["new", made, "--from", `${deck} · 4 slides a page · A4 · hidden slides too`], env);
  expect(said.exit).toBe(0);
  expect(said.text.split("\n")[0]).toContain('four.pdf: 2 pages, A4 portrait: the 7 slides of "gauges.pptx", 4 to a page.');
  expect(sizes(made)).toEqual(["A4 portrait", "A4 portrait"]);
  expect(pageMd(made, 1)).toContain(TITLES[3]);
  expect(pageMd(made, 2)).toContain(TITLES[6]);
});

it("draws a notes page a slide, the slide above its speaker notes", async () => {
  const f = besides({ "gauges.pptx": gaugeDeck() });
  const deck = f["gauges.pptx"] ?? "";
  const made = join(dirname(deck), "notes.pdf");
  const said = await runAo(["new", made, "--from", `${deck} · slides with notes`], env);
  expect(said.exit).toBe(0);
  expect(said.text.split("\n")[0]).toContain(
    'notes.pdf: 6 pages: the 6 slides of "gauges.pptx", each a page with its speaker notes under it.',
  );
  expect(pageMd(made, 2)).toContain("Where the gauges stand");
  expect(pageMd(made, 2)).toContain("Notes for slide 2");
  expect(pageMd(made, 4)).toContain("Notes for slide 5");
});

it("draws the slides one a page at the slide's size, and a deck between PDFs in the order given", async () => {
  const f = besides({ "gauges.pptx": gaugeDeck(), "terms.pdf": textPdf([{ lines: ["Terms of the loan"] }]) });
  const deck = f["gauges.pptx"] ?? "";
  const slides = join(dirname(deck), "slides.pdf");
  const one = await runAo(["new", slides, "--from", deck], env);
  expect(one.exit).toBe(0);
  expect(one.text.split("\n")[0]).toBe(
    'slides.pdf: 6 pages: the 6 slides of "gauges.pptx", one a page at the slide\'s size. gauges.pptx is as it was.',
  );
  expect(new Set(sizes(slides)).size).toBe(1);
  const packet = join(dirname(deck), "packet.pdf");
  const two = await runAo(["new", packet, "--from", f["terms.pdf"] ?? "", `${deck} · 2 slides a page`], env);
  expect(two.exit).toBe(0);
  expect(two.text.split("\n").slice(0, 2)).toEqual([
    "packet.pdf: 4 pages.",
    'Made of other files\' pages, in the order given: page 1 is the page of "terms.pdf" and pages 2-4 are the 6 slides of "gauges.pptx", 2 to a page. Those files are as they were.',
  ]);
  expect(pageMd(packet, 1)).toContain("Terms of the loan");
  expect(pageMd(packet, 4)).toContain("What we ask the board");
});
