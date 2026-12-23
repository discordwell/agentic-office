// Whether a document changed in something that no line tells of, or was only saved again, by the program that wrote it
// or by another.
import { readFileSync, writeFileSync } from "node:fs";
import { afterEach, expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { DEFAULT_LIMITS, openPackage, packageParts, partXml, replaceParts, savePackage } from "@agentic-office/service/core";
import { handChanges, handLost, isOtherwise } from "./check/by-hand.ts";
import { limitOf } from "./limit.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies, written } from "./testing/files.ts";
import { pdfBytes, stream } from "./testing/pdf-bytes.ts";
import { boxOf, smallDeck, titleOf } from "./testing/small-deck.ts";
import { para } from "./testing/toc.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const otherwise = (was: string, now: string): Promise<boolean> => isOtherwise(was, now, process.env, limitOf(process.env));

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
])("tells %s from a save, whichever program wrote it", async (_, files) => {
  const [was, now] = files();
  expect(await otherwise(was, now)).toBe(true);
  expect(await otherwise(was, savedAgain(now))).toBe(true);
  expect(await otherwise(was, savedAgain(was))).toBe(false);
  expect(await otherwise(savedAgain(was), was)).toBe(false);
});

it("says nothing of what another program only writes otherwise: a link's own blue, FALSE() for FALSE, a fill that the shape's style gives", async () => {
  const linked = (color: string, no: string): string => {
    const s = new XSheet("Berths");
    s.line(1, 1, [{ v: "Berth" }, { v: "Boat" }]);
    s.line(2, 1, [{ v: "A1", s: { font: { color } } }, { f: `VLOOKUP("A1",A1:B1,2,${no})`, v: "Tern" }]);
    return through(bookFile("Berths.xlsx", [s]), (xml, part) => (part.endsWith("sheet1.xml") ? xml.replace("</sheetData>", '</sheetData><hyperlinks><hyperlink ref="A2" location="Berths!B2"/></hyperlinks>') : xml));
  };
  const sign = (own: string): string =>
    through(written("Yard.pptx", smallDeck("Yard", [{ layout: "Title Only", pieces: [titleOf("Sheds"), boxOf("Sign", 3, "Mind the crane")] }])), (xml, part) => {
      if (!part.endsWith("slide1.xml")) return xml;
      const [open = "", sheds = ""] = xml.split(/(?=<p:sp>(?:(?!<p:sp>).)*name="Sign")/su);
      const styled = '<p:style><a:lnRef idx="0"><a:srgbClr val="1F6F8B"/></a:lnRef><a:fillRef idx="1"><a:srgbClr val="1F6F8B"/></a:fillRef><a:effectRef idx="0"><a:srgbClr val="1F6F8B"/></a:effectRef><a:fontRef idx="minor"/></p:style>';
      return `${open}${sheds.replace(/<a:noFill\/>/u, "").replace("</a:prstGeom>", `</a:prstGeom>${own}`).replace("<p:txBody>", `${styled}<p:txBody>`)}`;
    });
  const pairs = [[linked("0563C1", "FALSE"), linked("0000FF", "FALSE()")], [sign(""), sign('<a:solidFill><a:srgbClr val="1F6F8B"/></a:solidFill>')]] as const;
  for (const [was, now] of pairs) expect(await handChanges(was, now, process.env, limitOf(process.env))).toEqual([]);
  expect(await handChanges(sign(""), sign('<a:solidFill><a:srgbClr val="B8432F"/></a:solidFill>'), process.env, limitOf(process.env))).toEqual(['slide 1 "Sheds": "Mind the crane" is filled #B8432F now']);
});

it("tells a shape drawn on a PDF's page from a save that writes the same page otherwise", async () => {
  const plan = (body: string, look = ""): string =>
    written(
      "Towpath.pdf",
      pdfBytes([
        "<< /Type /Catalog /Pages 2 0 R >>",
        "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
        `<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] ${look} /Contents 4 0 R /Resources << /Font << /F 5 0 R >> >> >>`,
        stream("", body),
        "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>",
      ]),
    );
  const words = "BT /F 11 Tf 72 700 Td (The towpath is closed in March.) Tj ET";
  const was = plan(words);
  expect(await otherwise(was, plan(`q ${words} Q`, "/CropBox [0 0 612 792] /Rotate 0"))).toBe(false);
  expect(await otherwise(was, plan(`${words} 0.9 0.2 0.1 rg 72 600 120 40 re f`))).toBe(true);
  expect(await otherwise(was, plan(words, "/CropBox [40 40 572 752]"))).toBe(true);
});

const lost = async (was: string, by: string, now: string): Promise<string[] | undefined> => (await handLost(was, by, now, process.env, limitOf(process.env)))?.map((f) => `${f.at}: ${f.seen}`);
const BACK = "the file: the person changed it after your last turn in something ao cannot name, and that stands again as it was before";

it("names what has no line where a later version has it as it was before, whichever program wrote that, and not where it stands", async () => {
  const [was, by] = [deck(""), deck('<p:transition advTm="5000"/>')];
  const later = (file: string): string => through(file, (xml, part) => (part.endsWith("slide1.xml") ? xml.replace("Sheds", "Sheds and stores") : xml));
  expect(await handChanges(was, by, process.env, limitOf(process.env))).toEqual([]);
  expect(await lost(was, by, later(was))).toEqual([BACK]);
  expect(await lost(was, by, savedAgain(was))).toEqual([BACK]);
  expect(await lost(was, by, later(by))).toEqual([]);
  expect(await lost(was, by, savedAgain(by))).toEqual([]);
  expect(await lost(was, savedAgain(was), was)).toEqual([]);
  expect(await lost(book(1), book(2), book(1))).toEqual([BACK]);
});
