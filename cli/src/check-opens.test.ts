// ao check on a workbook that Excel would repair or not open: what is wrong, and that a save of ao puts it right where
// it does; and on a deck, whose links that lead to no part are named, but not those that name none.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { replaceParts, savePackage } from "@agentic-office/service/core";
import type { PartName } from "@agentic-office/types";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { withPart } from "./testing/book-part.ts";
import { bookFile } from "./testing/books.ts";
import { copied, removeCopies, written } from "./testing/files.ts";
import { packageOf, textOf } from "./testing/parts-read.ts";
import { boxOf, deckPart, smallDeck, titleOf } from "./testing/small-deck.ts";

afterEach(removeCopies);

const checked = async (file: string): Promise<string[]> => (await runAo(["check", file], { PATH: "" })).text.split("\n").filter((l) => l.startsWith("- "));

it("names a list that a sheet holds twice, which Excel repairs", async () => {
  const s = new XSheet("Crates");
  s.line(1, 1, [{ v: "Crate" }, { v: "Apples" }]);
  const file = bookFile("Crates.xlsx", [s]);
  expect(await checked(file)).toEqual([]);
  const margins = '<pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/>';
  writeFileSync(file, withPart(new Uint8Array(readFileSync(file)), "xl/worksheets/sheet1.xml", "</worksheet>", `${margins}${margins}</worksheet>`));
  expect(await checked(file)).toEqual([
    "- the file: Excel may ask to repair it or drop a part: /xl/worksheets/sheet1.xml: it holds <pageMargins> twice. Write it again from the file as it was, keeping what each part names.",
  ]);
});

it("names notes drawn under prefixes nothing declares, which the next save of ao puts right", async () => {
  const file = copied(join(import.meta.dirname, "testing", "openpyxl-note.xlsx"), "Crates.xlsx");
  const vml = "/xl/drawings/commentsDrawing1.vml" as PartName;
  const note = '<v:shape id="_x0000_s1027" type="#_x0000_t202"><v:fill color2="#ffffe1"/></v:shape>';
  const bytes = new TextEncoder().encode(textOf(packageOf(file), vml).replace("</xml>", `${note}</xml>`));
  const r = replaceParts(packageOf(file), [{ part: vml, bytes }]);
  if (!r.ok) throw new Error(r.refusal.detail);
  writeFileSync(file, savePackage(r.doc));
  expect(await checked(file)).toContainEqual(expect.stringMatching(/\.vml names prefixes it does not declare\. Open it with ao and save it with any change, which puts that right\.$/u));
});

it("names a deck's link that leads to no part, and not one to the next slide, whose id is empty", async () => {
  const file = written("Crates.pptx", smallDeck("Crates", [{ layout: "Title Only", pieces: [titleOf("Crates by yard"), boxOf("Next", 3, "On to the prices")] }]));
  const slide = "/ppt/slides/slide1.xml" as PartName;
  const linked = async (id: string): Promise<string[]> => {
    const link = `<a:hlinkClick xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="${id}" action="ppaction://hlinkshowjump?jump=nextslide"/>`;
    const text = deckPart(file, slide).replace(/(<p:cNvPr [^>]*name="Next"[^>]*?)\/?>(?:<\/p:cNvPr>)?/u, `$1>${link}</p:cNvPr>`);
    expect(text).toContain(link);
    const r = replaceParts(packageOf(file), [{ part: slide, text }]);
    if (!r.ok) throw new Error(r.refusal.detail);
    return checked(written("Linked.pptx", savePackage(r.doc)));
  };
  expect(await linked("")).toEqual([]);
  expect(await linked("rId77")).toEqual([
    "- the file: PowerPoint may ask to repair it or drop a part: /ppt/slides/slide1.xml uses rId77, which leads to no part. Write it again from the file as it was, keeping what each part names.",
  ]);
});
