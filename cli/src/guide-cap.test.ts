// The Word guide's length. An agent reads README.md whole at every open, so its words are paid for on every turn
// that follows; a rule added to it is paid for by cutting others. The file here holds every kind the guide speaks of
// in a memo of four parts: a table with filled cells, two footnotes, a footer with its own look, the file's title and
// author, and a table of contents out of date, whose sentence is the longer. Its own lines (its name, its headings and
// their lines, what it holds) are as long as such a memo's. Its short form, the facts alone, has a cap of its own.
import { readFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies } from "./testing/files.ts";
import { toc } from "./testing/toc.ts";
import { wordFileWithParts } from "./testing/word.ts";

afterEach(removeCopies);

/** The guide's cap, in characters, and its short form's. */
const CAP = 4732;
const SHORT_CAP = 3200;

const run = (text: string, props = ""): string =>
  `<w:r>${props === "" ? "" : `<w:rPr>${props}</w:rPr>`}<w:t xml:space="preserve">${text}</w:t></w:r>`;
const para = (text: string, style?: string): string =>
  `<w:p>${style === undefined ? "" : `<w:pPr><w:pStyle w:val="${style}"/></w:pPr>`}${run(text)}</w:p>`;
const note = (id: number): string => `<w:r><w:footnoteReference w:id="${id}"/></w:r>`;
const cell = (text: string, fill?: string): string =>
  `<w:tc><w:tcPr><w:tcW w:w="1800" w:type="dxa"/>${fill === undefined ? "" : `<w:shd w:val="clear" w:color="auto" w:fill="${fill}"/>`}</w:tcPr>${para(text)}</w:tc>`;
const row = (cells: readonly string[], fill?: string): string =>
  `<w:tr>${cells.map((c) => cell(c, fill)).join("")}</w:tr>`;
const TABLE = `<w:tbl><w:tblPr><w:tblStyle w:val="TableGrid"/><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid>${'<w:gridCol w:w="1800"/>'.repeat(5)}</w:tblGrid>${[
  row(["Option", "Year 1", "Year 2", "Fit-out", "Five years"], "D9E2F3"),
  row(["Stay", "$12", "$13", "None", "$60"]),
  row(["Move", "$11", "$11", "$40", "$95"]),
  row(["Wait", "$14", "$14", "None", "$28"]),
].join("")}</w:tbl>`;
const lines = (n: number, what: string): string[] =>
  Array.from({ length: n }, (_, k) => para(`${what} ${k + 1}.`));
const BODY = [
  para("Memorandum", "Title"),
  toc([
    [1, "Our reasons", "1"],
    [1, "What to do", "2"],
  ]),
  ...lines(6, "A line of the memo's head"),
  para("Our reason", "Heading1"),
  ...lines(9, "Why the lease matters"),
  para("The terms in short", "Heading1"),
  ...lines(5, "What the offer says"),
  `<w:p>${run("The table shows the rent")}${note(1)}${run(" and the costs")}${note(2)}${run(".")}</w:p>`,
  TABLE,
  para("The figures are before any rent-free period."),
  para("Further points for the board", "Heading1"),
  ...lines(2, "A point to weigh"),
  para("What to do", "Heading1"),
  ...lines(2, "A step to take"),
  '<w:sectPr><w:footerReference w:type="default" r:id="rIdFooter1"/><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr>',
].join("");
const FOOTER = `<w:p><w:pPr><w:jc w:val="center"/></w:pPr>${run("Quayside Halls · Internal", '<w:sz w:val="16"/><w:color w:val="595959"/>')}</w:p>`;

it("the Word guide of a document that holds all it speaks of stays at or under its cap", async () => {
  const file = wordFileWithParts(
    "Quayside halls memo.docx",
    BODY,
    [{ id: "rIdFooter1", file: "footer1.xml", kind: "footer", blocks: FOOTER }],
    {
      notes: ["Rents leave out the service charge.", "The fit-out and the move."],
      title: "The Quayside halls lease: where things stand",
      props: { author: "A. Writer" },
    },
  );
  expect((await runAo(["open", file], {})).exit).toBe(0);
  const guide = readFileSync(join(`${file}.ao`, "README.md"), "utf8");
  // The kinds the file holds each have their lines: a filled cell, the notes, the footer, a look of its own.
  for (const said of [
    "⟨merged above⟩",
    "notes.md, 2 footnotes",
    "own footer",
    "[ ] shows",
    "The table of contents is out of date",
  ])
    expect(guide).toContain(said);
  expect(guide.length).toBeLessThanOrEqual(CAP);
  expect((await runAo(["open", file, "--guide", "short"], {})).exit).toBe(0);
  const short = readFileSync(join(`${file}.ao`, "README.md"), "utf8");
  expect(short).toContain("⟨merged above⟩");
  expect(short.length).toBeLessThanOrEqual(SHORT_CAP);
});
