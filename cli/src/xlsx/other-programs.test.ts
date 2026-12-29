// Workbooks that openpyxl and LibreOffice wrote (testing/other-tools.py made them): what ao puts into a part goes in as that part writes itself, or Excel does not open the file.
import { readFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, test } from "vitest";
import { over } from "../../../calls/src/testing/over.ts";
import { removeCopies } from "../testing/files.ts";
import { packageOf, textOf, unread } from "../testing/parts-read.ts";
import { saved, savedAgain, type Edits, type Saved } from "../testing/receipt.ts";

afterEach(removeCopies);
const at = (name: string): string => join(import.meta.dirname, "../testing", `${name}.xlsx`);
const file = (name: string): Uint8Array => new Uint8Array(readFileSync(at(name)));
const part = (r: Saved, name: string): string => textOf(packageOf(r.path), name);
const refs = (xml: string): string[] => [...xml.matchAll(/<(?:autoFilter|sortState|sortCondition)\b[^>]*\bref="([^"]*)"/gu)].map((m) => m[1] ?? "");

const VML = "/xl/drawings/commentsDrawing1.vml", SHEET = "/xl/worksheets/sheet1.xml", DRAWING = "/xl/drawings/drawing1.xml";
const NOTE: Edits = { "sheets/Crates.md": (l) => [...l, "note on B2 by Store desk: Weigh them"] };

test("a note goes into the part that draws openpyxl's notes, one with no kind of shape or with nothing in it too, and every part still reads", async () => {
  const own = textOf(packageOf(at("openpyxl-note")), VML), bare = own.replace(/<ns2:shapetype.*?<\/ns2:shapetype>/su, "");
  expect(bare).not.toMatch(/_x0000_t202" c/u);
  for (const drawn of [own, bare, "<xml/>"]) {
    const r = await saved(over(file("openpyxl-note"), { [VML]: drawn }), NOTE);
    expect([r.exit, unread(r.path), r.model.sheets[0]?.notes.map((n) => n.text).sort()]).toEqual([0, [], ["Count again", "Weigh them"]]);
    expect([part(r, VML).match(/ id="_x0000_t202"/gu)?.length, part(r, VML).match(/<v:shape /gu)?.length]).toEqual([1, 1]);
  }
});

test("a new sheet, its repeated heading, a print area and tables go into lists that openpyxl leaves empty", async () => {
  const empty = over(file("openpyxl-note"), { [SHEET]: (xml) => xml.replace("</worksheet>", '<tableParts count="0"/></worksheet>') });
  const long = ["1 | Gauge | Level", ...Array.from({ length: 60 }, (_, k) => `${k + 2} | Gauge ${k + 1} | ${k * 3}`)];
  const r = await saved(empty, {
    "book.md": (l) => [...l.map((x) => (x.startsWith("1. Crates") ? `${x} · prints only A1:B3` : x)), "Millrace"],
    "sheets/Millrace.md": () => long,
    "sheets/Crates.md": (l) => [...l, "D1: Gauge", "E1: Level", "D2: Weir", "E2: 3"],
    "format.md": (l) => [...l, "## Crates", "A1:B3: table Shelves", "D1:E2: table Gauges"],
  });
  expect([r.exit, r.under("Not written, to fix:"), unread(r.path), r.held("Millrace!B61")]).toEqual([0, [], [], 177]);
  expect(part(r, "/xl/workbook.xml").match(/<definedNames>.*<\/definedNames>/u)?.[0]).toMatch(/^<definedNames>(?:<definedName [^>]*>(?:Crates!\$A\$1:\$B\$3|Millrace!\$1:\$1)<\/definedName>){2}<\/definedNames>$/u);
  expect(part(r, SHEET).match(/<tablePart.*<\/tableParts>/gu)).toEqual([expect.stringMatching(/^<tableParts count="2">(?:<tablePart [^>]*\/>){2}<\/tableParts>$/u)]);
});

test("charts go into a drawing that stands empty, as LibreOffice and Google Sheets leave one, each with a number of its own", async () => {
  const chart = (title: string, place: string): string => `chart: column "${title}" · at ${place} · categories A2:A5 · series D2:D5 named D1`;
  const first = await saved(file("libreoffice-filters"), { "charts.md": (l) => [...l.filter((x) => x !== "(no charts)"), "## Beta", chart("Rounds", "F2:L15")] });
  const r = await savedAgain(first.path, { "charts.md": (l) => [...l, chart("Points", "F17:L30")] });
  expect([r.exit, r.under("Not written, to fix:"), unread(r.path)]).toEqual([0, [], []]);
  expect(r.model.sheets[1]?.charts.map((c) => c.title)).toEqual(["Rounds", "Points"]);
  const ids = [...part(r, DRAWING.replace("1", "2")).matchAll(/<xdr:cNvPr [^>]*\bid="(\d+)"/gu)].map((m) => m[1]);
  expect([ids.length, new Set(ids).size]).toEqual([2, 2]);
});

test("filter buttons moved by their line take their sort along, its own first row kept, and never leave a row hidden under no criterion", async () => {
  const to = (from: string, now: string) => (l: string[]): string[] => l.map((x) => (x === `# filter buttons on ${from}` ? `# filter buttons on ${now}` : x));
  for (const [name, now] of [["openpyxl-filters", ["A1:D7", "A1:D7", "D2:D7"]], ["libreoffice-filters", ["A1:D7", "A2:D7", "A2:A7"]]] as const) {
    const r = await saved(file(name), { "sheets/Beta.md": (l) => [...to("A1:D5", "A1:D7")(l), "6 | Round 6 | n6 | m6 | 1", "7 | Round 7 | n7 | m7 | 2"] });
    expect([r.exit, refs(part(r, "/xl/worksheets/sheet2.xml"))]).toEqual([0, now]);
  }
  for (const name of ["openpyxl-criteria", "libreoffice-criteria"]) {
    const r = await saved(file(name), { "sheets/Data.md": to("A1:C6", "B1:C6") });
    const s = r.model.sheets[0];
    expect([r.under("Not written, to fix:").length, refs(part(r, SHEET)), [3, 4, 6].filter((n) => s?.rows.get(n)?.hidden === true)]).toEqual([1, ["A1:C6"], [3, 4, 6]]);
  }
});
