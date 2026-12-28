// Tables, filters and frames in a join: what each side did to one of them keeps the file whole and every formula on its cells.
import { DEFAULT_LIMITS, openPackage, replaceParts, savePackage } from "@agentic-office/service/core";
import type { PartName } from "@agentic-office/types";
import { expect, test } from "vitest";
import { change, compare, join, read, type BookEdit, type BookJoined } from "../index.ts";
import { book, partsOf, type Given, type SheetGiven } from "../testing/book.ts";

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
const lines = async (file: Uint8Array): Promise<Record<string, string>> => {
  const r = await read(file);
  if (!r.ok || r.format !== "workbook") throw new Error(JSON.stringify(r));
  return Object.fromEntries([...r.lines.map((l) => [l.line, l.text]), ...r.cells.map((c) => [`${c.sheet}!${c.cell}`, c.formula ?? String(c.value)])]);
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

/** A table of berths, and a sum of its metres on another sheet. */
const berths = (rows: readonly (readonly Given[])[], name = "Quay", sum = `SUM(${name}[Metres])`, value = 17): Uint8Array =>
  book([
    { name: "Berths", rows, table: { name, ref: `A1:${"ABCDEF"[(rows[0]?.length ?? 1) - 1]}${rows.length}`, columns: (rows[0] ?? []).map(String) } },
    { name: "Dues", rows: [["Sum", { f: sum, v: value }]] },
  ]);
const ROWS = [["Berth", "Metres", "Rate"], ["B1", 8, 2], ["B2", 9, 3]];
const BASE = berths(ROWS);
const LONGER = berths([...ROWS, ["B3", 7, 1]], "Quay", "SUM(Quay[Metres])", 24);

test("a column dragged inside a table takes its name along, and a sum of it reads what it read", async () => {
  const theirs = berths([["Metres", "Berth", "Rate"], [8, "B1", 2], [9, "B2", 3]]);
  const r = await joined(BASE, theirs, LONGER);
  expect(await lines(r.file)).toMatchObject({ "Berths!A1": "Metres", "Berths!A4": "7", "Dues!B1": "=SUM(Quay[Metres])", "names:Quay": "table Quay: Berths!A1:C4" });
  expect(partsOf(r.file).get("/xl/tables/table1.xml")).toMatch(/name="Metres".*name="Berth".*name="Rate"/su);
  expect((await joined(BASE, theirs, r.file)).changes).toEqual([]);
});

test("a table renamed on one side has its new name in every formula, and the rows of the other", async () => {
  const theirs = berths(ROWS, "Wharf");
  for (const [a, b] of [[theirs, LONGER], [LONGER, theirs]] as const) {
    const r = await joined(BASE, a, b);
    expect(await lines(r.file)).toMatchObject({ "names:Wharf": "table Wharf: Berths!A1:C4", "Dues!B1": "=SUM(Wharf[Metres])" });
    expect((await lines(r.file))["names:Quay"]).toBeUndefined();
    expect(r.notes).toEqual([]);
  }
});

test("a formula that names a table which the file has as a plain list reads its cells", async () => {
  const plain = book([{ name: "Berths", rows: ROWS }, { name: "Dues", rows: [["Sum", { f: "SUM(Berths!$B$2:$B$3)", v: 17 }]] }]);
  const theirs = await saved([{ cell: "Dues!B3", formula: "=MAX(Quay[Rate])" }], BASE);
  expect(await lines((await joined(BASE, theirs, plain)).file)).toMatchObject({ "Dues!B3": "=MAX(Berths!$C$2:$C$3)" });
});

test("the last column taken out of a table leaves no heading without a name, and one put in has a heading", async () => {
  const narrow = await joined(BASE, await saved([{ remove: "Berths!C:C" }], BASE), BASE);
  expect((await lines(narrow.file))["names:Quay"]).toBe("table Quay: Berths!A1:B3");
  expect(narrow.notes).toEqual([]);
  const list = book([{ name: "Berths", rows: ROWS }]);
  const wider = await saved([{ into: "Berths", text: "insert 1 column after A" }], list);
  const table = book([{ name: "Berths", rows: ROWS, table: { name: "Quay", ref: "A1:C3", columns: ["Berth", "Metres", "Rate"] } }]);
  expect(await lines((await joined(list, wider, table)).file)).toMatchObject({ "Berths!B1": "Column1", "Berths!C1": "Metres", "names:Quay": "table Quay: Berths!A1:D3" });
});

test("both sides give a table a column of one name: the second has another, in its heading too", async () => {
  const mine = berths([["Berth", "Notes", "Metres", "Rate"], ["B1", "dry", 8, 2], ["B2", "deep", 9, 3]]);
  const theirs = berths([["Berth", "Metres", "Rate", "Notes"], ["B1", 8, 2, "mossy"], ["B2", 9, 3, "ok"]]);
  const r = await joined(BASE, theirs, mine);
  expect(await lines(r.file)).toMatchObject({ "Berths!B1": "Notes", "Berths!E1": "Notes2", "Berths!E2": "mossy", "names:Quay": "table Quay: Berths!A1:E3" });
});

test("a filter over a table is the table's own, and a table made a filtered list again is one", async () => {
  const list = book([{ name: "Berths", rows: ROWS }]);
  const table = book([{ name: "Berths", rows: ROWS, table: { name: "Quay", ref: "A1:C3", columns: ["Berth", "Metres", "Rate"] } }]);
  const filtered = await saved([{ into: "Berths", part: "looks", text: "A1:C3: filter" }], list);
  const sheet = (f: Uint8Array): string => partsOf(f).get("/xl/worksheets/sheet1.xml") ?? "";
  expect(sheet((await joined(list, filtered, table)).file)).not.toContain("<autoFilter");
  const back = await joined(table, filtered, table);
  expect(sheet(back.file)).toContain('<autoFilter ref="A1:C3"');
  expect(sheet(back.file)).not.toContain("tablePart");
  const there = await joined(filtered, table, filtered);
  expect(sheet(there.file)).not.toContain("<autoFilter");
  expect(await between(table, there.file)).toEqual([]);
});

const HIRES: SheetGiven = { name: "Hires", rows: [["Boat", "Fee"], ["Gig 1", 24], ["Gig 2", 27], ["Gig 3", 30]] };
const PLAIN = book([HIRES, { name: "Berths", rows: [["Berth", "Metres"], ["B1", 8]] }]);
const CHART: BookEdit = { into: "Hires", part: "charts", text: 'chart: column "Fees" · at D2:J16 · categories A2:A4 · series B2:B4 named B1' };

test("a chart from a file whose drawing binds its names otherwise comes over as one that programs read", async () => {
  const theirs = withPart(await saved([CHART], PLAIN), "/xl/drawings/drawing1.xml", (xml) =>
    xml.replace(/ xmlns:xdr="[^"]*"/gu, "").replace(/<(\/?)xdr:/gu, "<$1").replace("<wsDr", '<wsDr xmlns="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"'));
  const now = await saved([{ into: "Berths", part: "charts", text: 'chart: column "Metres" · at D2:J16 · categories A2:A2 · series B2:B2 named B1' }], PLAIN);
  for (const onto of [PLAIN, now]) expect(await between(onto, (await joined(PLAIN, theirs, onto)).file)).toEqual([expect.stringMatching(/^charts:Hires!1: null ⇒ chart 1: column "Fees"/u)]);
});

test("a sheet is not taken out from under a comment that somebody wrote on it, and a name of a sheet that is gone leads nowhere", async () => {
  const theirs = await saved([{ remove: "Berths" }], PLAIN);
  const now = await saved([{ cell: "Berths!A2", comment: "Ask before this goes" }], PLAIN);
  const r = await joined(PLAIN, theirs, now);
  expect(r.clashes).toMatchObject([{ line: "Berths", base: "Berths", theirs: null, now: "Berths", stands: "now" }]);
  expect(r.file).toBe(now);
  const named = book([HIRES, { name: "Berths", rows: [["Berth", "Metres"], ["B1", 8]] }], '<definedName name="Longest">Berths!$B$2</definedName>');
  expect((await lines((await joined(PLAIN, theirs, named)).file))["names:Longest"]).toBe("Longest: #REF!");
});

test("what now changed of a chart or a list that no line tells is not lost for another change of it", async () => {
  const base = await saved([CHART, { into: "Hires", part: "rules", text: "validation A2:A4: takes one of: Gig 1, Gig 2" }], PLAIN);
  const theirs = await saved([{ line: "charts:Hires!1", text: 'chart 1: column "Fees 2027" · at D2:J16 · categories A2:A4 · series B2:B4 named B1' }, { line: "rules:Hires!A2:A4", text: "validation A2:A4: takes one of: Gig 1, Gig 2, Gig 3" }], base);
  const wide = withPart(base, "/xl/charts/chart1.xml", (xml) => xml.replace(/<c:gapWidth val="\d+"\/>/u, '<c:gapWidth val="33"/>'));
  const now = withPart(wide, "/xl/worksheets/sheet1.xml", (xml) => xml.replace("<dataValidation ", '<dataValidation errorTitle="Boats" error="One of ours" '));
  const r = await joined(base, theirs, now);
  expect(r.clashes).toMatchObject([{ line: "charts:Hires!1", stands: "now" }]);
  expect(partsOf(r.file).get("/xl/charts/chart1.xml")).toContain('<c:gapWidth val="33"/>');
  expect(partsOf(r.file).get("/xl/worksheets/sheet1.xml")).toMatch(/errorTitle="Boats"[^>]*>.*Gig 3/su);
});

test("cells are not merged over what somebody typed meanwhile, nor is a value written under merged cells", async () => {
  const merged = await saved([{ into: "Hires", part: "looks", text: "A6:C6: merged" }], PLAIN);
  const typed = await saved([{ cell: "Hires!B6", value: 7 }], PLAIN);
  for (const [theirs, now] of [[merged, typed], [typed, merged]] as const) {
    const r = await joined(PLAIN, theirs, now);
    expect(r.notes).toMatchObject([{ code: "not_brought" }]);
    expect(r.differs).not.toEqual([]);
    expect(r.file).toBe(now);
  }
});

test("what no line has words for is said, and a sheet that is new has it", async () => {
  const LOCK = '<sheetProtection sheet="1" objects="1" scenarios="1"/>';
  const locked = book([{ ...HIRES, after: LOCK }, { name: "Berths", rows: [["Berth", "Metres"], ["B1", 8]] }]);
  const seen = await compare(PLAIN, locked);
  expect(seen).toMatchObject({ ok: true, changes: [], notes: [{ code: "no_word", line: "Hires" }] });
  const r = await joined(PLAIN, locked, PLAIN);
  expect(r.notes).toMatchObject([{ code: "no_word", line: "Hires", said: expect.stringContaining("did not come over") }]);
  const more = book([HIRES, { name: "Berths", rows: [["Berth", "Metres"], ["B1", 8]] }, { name: "Rules", rows: [["Paid on the day"]], after: LOCK }]);
  const there = await joined(PLAIN, more, PLAIN);
  const added = [...partsOf(there.file)].filter(([name]) => !partsOf(PLAIN).has(name)).map(([, xml]) => xml);
  expect(added.join()).toContain('<sheetProtection sheet="1"');
  expect(await between(more, there.file)).toEqual([]);
});

test("words of a cell that somebody made bold stay so where they go", async () => {
  const base = book([{ name: "Notes", rows: [["Boat", "Word"], ["Gig 1", "Mind the tide"], ["Gig 2", "Dry"]] }]);
  const theirs = withPart(base, "/xl/worksheets/sheet1.xml", (xml) => xml.replace(/<is><t[^>]*>Dry<\/t><\/is>/u, '<is><r><t xml:space="preserve">Dry since </t></r><r><rPr><b/></rPr><t>May</t></r></is>'));
  const wide = await saved([{ into: "Notes", text: "insert 1 column after A" }], base);
  for (const now of [base, wide]) {
    const r = await joined(base, theirs, now);
    expect(partsOf(r.file).get("/xl/worksheets/sheet1.xml")).toMatch(/<r><t[^>]*>Dry since <\/t><\/r><r><rPr><b\/><\/rPr><t>May<\/t><\/r>/u);
  }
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

test("a chart that reads what a join changed shows it, and keeps no word that was taken out", async () => {
  const base = await saved([CHART, { cell: "Hires!A2", value: "Osprey" }], PLAIN);
  const theirs = await saved([{ cell: "Hires!A2", value: "Gig 1" }, { cell: "Hires!B3", value: 99 }], base);
  const r = await joined(base, theirs, await saved([{ cell: "Hires!B4", value: 31 }], base));
  const drawn = partsOf(r.file).get("/xl/charts/chart1.xml") ?? "";
  expect([...drawn.matchAll(/<c:v>([^<]*)/gu)].map((m) => m[1])).toEqual(["Fee", "Gig 1", "Gig 2", "Gig 3", "24", "99", "31"]);
  expect([...partsOf(r.file).values()].some((xml) => xml.includes("Osprey"))).toBe(false);
});

test("words within a cell that somebody only made bold are said by a note", async () => {
  const bold = withPart(PLAIN, "/xl/worksheets/sheet2.xml", (xml) => xml.replace(/<is><t[^>]*>Berth<\/t><\/is>/u, "<is><r><t>Ber</t></r><r><rPr><b/></rPr><t>th</t></r></is>"));
  const seen = await compare(PLAIN, bold);
  expect(seen).toMatchObject({ ok: true, changes: [], notes: [{ code: "no_word", line: "Berths" }] });
  expect(await compare(bold, bold)).toMatchObject({ ok: true, notes: [] });
  // Other letters of it, the words and all the rest being the same.
  const other = withPart(bold, "/xl/worksheets/sheet2.xml", (xml) => xml.replace("<t>Ber</t>", "<t>Be</t>").replace("<t>th</t>", "<t>rth</t>"));
  expect(await compare(bold, other)).toMatchObject({ ok: true, changes: [], notes: [{ code: "no_word", line: "Berths" }] });
});
