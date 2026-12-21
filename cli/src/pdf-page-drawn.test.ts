// page-order.md's line that brings in a deck's pages, `all of "slate.pptx" · 3 slides a page`, where no LibreOffice
// is installed to draw it: left out with its reason and what to do, while the rest of the list is written. Print
// settings ao does not read, or written after a PDF, are left out the same way. pdf-page-drawn.harness.ts holds what
// LibreOffice draws.
import { rmSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { footerDeck } from "./testing/decks.ts";
import { besides, folderLines, removeFolders, textPdf } from "./testing/page-files.ts";

afterEach(removeFolders);

const NONE = { PATH: "/nonexistent" };
const minutes = textPdf([{ lines: ["Minutes of the spring meeting"] }, { lines: ["Actions agreed"] }]);
const pageLines = (file: string): string[] =>
  folderLines(file, "page-order.md").filter((l) => l.startsWith("{"));
function writeOrder(file: string, lines: readonly string[]): void {
  const at = join(`${file}.ao`, "page-order.md");
  rmSync(at, { force: true });
  writeFileSync(at, `${lines.join("\n")}\n`);
}

it("leaves out a deck it cannot draw with no LibreOffice here, says what to do, and writes the rest", async () => {
  const f = besides({ "minutes.pdf": minutes, "slate.pptx": footerDeck() });
  const file = f["minutes.pdf"] ?? "";
  await runAo(["open", file], NONE);
  const [one = ""] = pageLines(file);
  writeOrder(file, [one, 'all of "slate.pptx" · 3 slides a page, lines for notes']);
  const said = await runAo(["save", file], NONE);
  expect(said.exit).toBe(1);
  expect(said.text.split("\n")[0]).toBe("minutes.pdf: 1 page.");
  expect(said.text).toContain(
    'page-order.md line 2 all of "slate.pptx" · 3 slides a page, lines for notes: drawing "slate.pptx" as pages needs LibreOffice (soffice), which is not installed here: nothing was brought in from it. Install it, or export a PDF from PowerPoint, put it beside this file and bring that PDF in.',
  );
  expect(pageLines(file)).toHaveLength(1);
});

it("leaves out print settings it does not read and print settings after a PDF, naming what to write", async () => {
  const f = besides({ "minutes.pdf": minutes, "slate.pptx": footerDeck() });
  const file = f["minutes.pdf"] ?? "";
  writeFileSync(join(dirname(file), "agenda.pdf"), textPdf([{ lines: ["Agenda"] }]));
  await runAo(["open", file], NONE);
  const [one = "", two = ""] = pageLines(file);
  writeOrder(file, [one, 'all of "slate.pptx" · in colour', 'all of "agenda.pdf" · 2 slides a page', two]);
  const said = await runAo(["save", file], NONE);
  expect(said.exit).toBe(1);
  expect(said.text).toContain(
    'page-order.md line 2 all of "slate.pptx" · in colour: "in colour" is not a print setting ao reads for a deck: write `slides`',
  );
  expect(said.text).toContain(
    'page-order.md line 3 all of "agenda.pdf" · 2 slides a page: print settings are for a Word file, workbook or deck, and a PDF\'s pages come as they are: write `all of "agenda.pdf"`',
  );
});
