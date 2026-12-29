// Tables, filters and frames in a join: what each side did to one of them keeps the file whole and every formula on its cells.
import { DEFAULT_LIMITS, openPackage, replaceParts, savePackage } from "@agentic-office/service/core";
import type { PartName } from "@agentic-office/types";
import { expect, test } from "vitest";
import { change, compare, join, type BookEdit, type BookJoined } from "../index.ts";
import { book, partsOf, type SheetGiven } from "../testing/book.ts";

const BY = { author: "Ann Teal", now: new Date("2027-03-02T09:00:00Z") };
const saved = async (edits: readonly BookEdit[], file: Uint8Array): Promise<Uint8Array> => {
  const r = await change(file, edits, BY);
  if (!r.ok) throw new Error(JSON.stringify(r));
  return r.file;
};
const joined = async (base: Uint8Array, theirs: Uint8Array, now: Uint8Array, more = {}): Promise<BookJoined> => {
  const r = await join({ base, theirs, now }, { author: "Ann Teal", ...more });
  if (!r.ok || r.format !== "workbook") throw new Error(JSON.stringify(r));
  return r;
};
const between = async (a: Uint8Array, b: Uint8Array): Promise<string[]> => {
  const r = await compare(a, b);
  if (!r.ok) throw new Error(JSON.stringify(r));
  return r.changes.map((c) => `${c.line}: ${c.was} ⇒ ${c.now}`);
};
/** The file with one part's text made another. */
const withPart = (file: Uint8Array, name: string, to: (xml: string) => string): Uint8Array => {
  const opened = openPackage(file, DEFAULT_LIMITS, ["spreadsheet"]);
  if (!opened.ok) throw new Error(opened.refusal.detail);
  const was = Buffer.from(partsOf(file).get(name) ?? "", "latin1").toString("utf8");
  const text = to(was);
  if (text === was) throw new Error(`${name} is as it was`);
  const made = replaceParts(opened.doc, [{ part: name as PartName, text }]);
  if (!made.ok) throw new Error(made.refusal.detail);
  return savePackage(made.doc);
};

const HIRES: SheetGiven = { name: "Hires", rows: [["Boat", "Fee"], ["Gig 1", 24], ["Gig 2", 27], ["Gig 3", 30]] };
const PLAIN = book([HIRES, { name: "Berths", rows: [["Berth", "Metres"], ["B1", 8]] }]);
const CHART: BookEdit = { into: "Hires", part: "charts", text: 'chart: column "Fees" · at D2:J16 · categories A2:A4 · series B2:B4 named B1' };

test("a chart from a file whose drawing binds its names otherwise comes over as one that programs read", async () => {
  const theirs = withPart(await saved([CHART], PLAIN), "/xl/drawings/drawing1.xml", (xml) =>
    xml.replace(/ xmlns:xdr="[^"]*"/gu, "").replace(/<(\/?)xdr:/gu, "<$1").replace("<wsDr", '<wsDr xmlns="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"'));
  const now = await saved([{ into: "Berths", part: "charts", text: 'chart: column "Metres" · at D2:J16 · categories A2:A2 · series B2:B2 named B1' }], PLAIN);
  for (const onto of [PLAIN, now]) expect(await between(onto, (await joined(PLAIN, theirs, onto)).file)).toEqual([expect.stringMatching(/^charts:Hires!1: null ⇒ chart 1: column "Fees"/u)]);
});

test("a sheet that is new comes with its shapes, each with a number of its own", async () => {
  const chart: BookEdit = { into: "Map", part: "charts", text: 'chart: column "Metres" · at D2:J16 · categories A1:A2 · series B1:B2' };
  const sheet = await saved([{ addSheet: "Map" }, { cells: "Map!A1:B2", values: [["Pier 4", 8], ["Pier 5", 9]] }, chart], PLAIN);
  const shape = (id: number, words: string): string => `<xdr:sp macro="" textlink=""><xdr:nvSpPr><xdr:cNvPr id="${id}" name="Shape ${id}"/><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr/><xdr:txBody><a:bodyPr/><a:p><a:r><a:t>${words}</a:t></a:r></a:p></xdr:txBody></xdr:sp>`;
  const at = (inner: string): string => `<xdr:twoCellAnchor><xdr:from><xdr:col>0</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>4</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>2</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>8</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>${inner}<xdr:clientData/></xdr:twoCellAnchor>`;
  const group = `<xdr:grpSp><xdr:nvGrpSpPr><xdr:cNvPr id="7" name="Group"/><xdr:cNvGrpSpPr/></xdr:nvGrpSpPr><xdr:grpSpPr/>${shape(8, "North gate")}${shape(9, "South gate")}</xdr:grpSp>`;
  const theirs = withPart(sheet, "/xl/drawings/drawing1.xml", (xml) => xml.replace(/<\/xdr:wsDr>/u, `${at(group)}${at(shape(10, "Slipway"))}</xdr:wsDr>`));
  const made = partsOf((await joined(PLAIN, theirs, PLAIN)).file).get("/xl/drawings/drawing1.xml") ?? "";
  for (const words of ["North gate", "South gate", "Slipway"]) expect(made).toContain(words);
  const ids = [...made.matchAll(/cNvPr id="(\d+)"/gu)].map((m) => m[1]);
  expect(ids).toHaveLength(5);
  expect(new Set(ids).size).toBe(5);
});

