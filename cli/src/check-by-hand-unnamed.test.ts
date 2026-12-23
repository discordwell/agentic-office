// Whether a document changed in something that no line tells of, or was only saved again, by the program that wrote it
// or by another.
import { readFileSync, writeFileSync } from "node:fs";
import { afterEach, expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { DEFAULT_LIMITS, openPackage, packageParts, partXml, replaceParts, savePackage } from "@agentic-office/service/core";
import { isOtherwise } from "./check/by-hand.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies, written } from "./testing/files.ts";
import { smallDeck, titleOf } from "./testing/small-deck.ts";
import { para } from "./testing/toc.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

/** The file at `path` in a folder of its own, each part's text passed through `edit`. */
function through(path: string, edit: (xml: string, part: string) => string): string {
  const opened = openPackage(new Uint8Array(readFileSync(path)), DEFAULT_LIMITS, ["wordprocessing", "spreadsheet", "presentation"]);
  if (!opened.ok) throw new Error(opened.refusal.detail);
  const parts = packageParts(opened.doc).flatMap(({ name }) => {
    const read = partXml(opened.doc, name);
    return read?.ok === true ? [{ part: name, was: read.xml.text, text: edit(read.xml.text, name) }] : [];
  });
  const r = replaceParts(opened.doc, parts.filter((p) => p.was !== p.text));
  if (!r.ok) throw new Error(r.refusal.detail);
  const to = written(path.replace(/^.*\//u, ""), new Uint8Array());
  writeFileSync(to, savePackage(r.doc));
  return to;
}
/** As another program writes it: every part anew, with stamps of its own. */
const savedAgain = (path: string): string => through(path, (xml) => `${xml.replaceAll("<w:p>", '<w:p w:rsidR="00A1B2C3">').replaceAll(/ (?:dirty|lang)="[^"]*"/gu, "")}\n`);

const letter = (left: number): string => through(wordFile("Mooring.docx", para("The mooring is let by the year.") + para("The key hangs in the shed.")), (xml) => xml.replace('w:left="1440"', `w:left="${left}"`));
const deck = (advance: string): string =>
  through(written("Yard.pptx", smallDeck("Yard", [{ layout: "Title Only", pieces: [titleOf("Sheds")] }, { layout: "Title Only", pieces: [titleOf("Cranes")] }])), (xml, part) =>
    part.endsWith("slide2.xml") ? xml.replace("</p:cSld>", `</p:cSld>${advance}`) : xml,
  );
const book = (frozen: number): string => {
  const s = new XSheet("Berths");
  [["Berth", "Boat"], ["A1", "Tern"], ["A2", "Plover"]].forEach((row, k) => s.line(k + 1, 1, row.map((v) => ({ v }))));
  return through(bookFile("Berths.xlsx", [s]), (xml, part) =>
    part.endsWith("sheet1.xml") && frozen > 0 ? xml.replace(/<sheetViews>.*?<\/sheetViews>/su, "").replace("<sheetData>", `<sheetViews><sheetView workbookViewId="0"><pane ySplit="${frozen}" topLeftCell="A${frozen + 1}" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews><sheetData>`) : xml,
  );
};

it.each<[what: string, files: () => [was: string, now: string]]>([
  ["a page's margin", () => [letter(1440), letter(2880)]],
  ["a slide that goes on by itself", () => [deck(""), deck('<p:transition advTm="5000"/>')]],
  ["the rows that stay in sight", () => [book(1), book(2)]],
])("tells %s from a save, whichever program wrote it", (_, files) => {
  const [was, now] = files();
  expect(isOtherwise(was, now)).toBe(true);
  expect(isOtherwise(was, savedAgain(now))).toBe(true);
  expect(isOtherwise(was, savedAgain(was))).toBe(false);
  expect(isOtherwise(savedAgain(was), was)).toBe(false);
});
