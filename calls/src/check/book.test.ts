// check, of a workbook: what it holds beside what its reader sees, by its cells, as data.
import { expect, test } from "vitest";
import { change, check, type Held } from "../index.ts";
import { book, partsOf } from "../testing/book.ts";
import { over, related } from "../testing/over.ts";

const OFFICE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const MAIN = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"';
async function of<K extends Held["kind"]>(file: Uint8Array, kind: K): Promise<Extract<Held, { kind: K }>[]> {
  const r = await check(file);
  if (!r.ok) throw new Error(r.refused[0]?.said);
  expect(r.format).toBe("workbook");
  return r.holds.filter((h): h is Extract<Held, { kind: K }> => h.kind === kind);
}

test("sheets, rows and columns that do not show are told with their words, and empty ones are not", async () => {
  const file = book([
    { name: "Fees", rows: [["Boat", "Fee", "Cost"], ["Gig", 27, 20], ["Yawl", 40, 31], ["Skiff", 12, 9]], before: '<cols><col min="3" max="3" width="9" hidden="1" customWidth="1"/><col min="7" max="9" width="9" hidden="1"/></cols>' },
    { name: "Old fees", rows: [["Gig", 25]], state: "hidden" },
  ]);
  const hidden = over(file, { "/xl/worksheets/sheet1.xml": (xml) => xml.replace('<row r="2">', '<row r="2" hidden="1">').replace('<row r="3">', '<row r="3" hidden="1">') });
  expect(await of(hidden, "hidden")).toMatchObject([
    { what: "rows", cells: "2:3", count: 2, text: "Gig | 27 | 20 | Yawl | 40 | 31", lines: ["Fees!2:3"] },
    { what: "columns", cells: "C:C", count: 1, text: "Cost | 20 | 31 | 9", lines: ["Fees!C:C"] },
    { what: "sheet", text: "Old fees", lines: ["Old fees"] },
  ]);
});

test("notes on cells and places to fill in stand on their cells; a formula in brackets is no such place", async () => {
  const noted = await change(book([{ name: "Hire", rows: [["Client", "[Client]"], ["Ion", "[M+H]"], ["Table", "[#Headers]"], ["Sum", "«The sum»"]] }]), [{ cell: "Hire!A1", comment: "Which one?" }], { author: "Tove Berg", now: new Date("2027-03-01T09:00:00Z") });
  if (!noted.ok) throw new Error(noted.refused[0]?.said);
  expect(await of(noted.file, "comment")).toMatchObject([{ author: "Tove Berg", text: "Which one?", settled: false, lines: ["Hire!A1"] }]);
  expect(await of(noted.file, "open_place")).toMatchObject([{ name: "Client", mark: "[Client]", sure: true, lines: ["Hire!B1"] }, { name: "The sum", sure: false, lines: ["Hire!B4"] }]);
});

test("a link to a file, the workbook that a formula reads with the cells kept of it, and where data comes from are told once each", async () => {
  const file = over(book([{ name: "Fees", rows: [["Boat"], ["Gig"]], after: '<hyperlinks><hyperlink ref="A2" r:id="rIdL"/></hyperlinks>' }]), {
    "/xl/worksheets/_rels/sheet1.xml.rels": related(`<Relationship Id="rIdL" Type="${OFFICE}/hyperlink" Target="file:///C:/Users/ann/gig.xlsx" TargetMode="External"/>`),
    "/xl/_rels/workbook.xml.rels": related(`<Relationship Id="rIdX" Type="${OFFICE}/externalLink" Target="externalLinks/externalLink1.xml"/><Relationship Id="rIdC" Type="${OFFICE}/connections" Target="connections.xml"/>`),
    "/xl/workbook.xml": (xml) => xml.replace("</workbook>", '<externalReferences><externalReference r:id="rIdX"/></externalReferences></workbook>'),
    "/xl/externalLinks/externalLink1.xml": `<externalLink ${MAIN}><externalBook r:id="rId1"><sheetNames><sheetName val="Wages"/></sheetNames><sheetDataSet><sheetData sheetId="0"><row r="1"><cell r="A1" t="str"><v>Karl Wren &amp; Co</v></cell></row></sheetData></sheetDataSet></externalBook></externalLink>`,
    "/xl/externalLinks/_rels/externalLink1.xml.rels": related(`<Relationship Id="rId1" Type="${OFFICE}/externalLinkPath" Target="wages.xlsx" TargetMode="External"/>`),
    "/xl/connections.xml": `<connections ${MAIN}><connection id="1" name="fees" type="1"><dbPr connection="Provider=ACE;Data Source=C:\\data\\fees.accdb;Password=oar" command="Fees"/></connection><connection id="2" name="q" type="5"><dbPr connection="Provider=Mashup;Data Source=$Workbook$;Location=q" command="q"/></connection></connections>`,
  });
  expect((await of(file, "path")).map((h) => [h.as, h.path, h.lines])).toEqual([["link", "file:///C:/Users/ann/gig.xlsx", ["Fees!A2"]], ["workbook", "wages.xlsx", []], ["data", "C:\\data\\fees.accdb", []]]);
  expect((await of(file, "path")).at(-1)?.said).toContain("keeps the password");
  expect(await of(file, "left_in_file")).toMatchObject([{ text: "Karl Wren & Co", in: "xl/externalLinks/externalLink1.xml" }]);
});

test("words that no cell holds any more are told from the list of strings", async () => {
  const file = book([{ name: "Crew", rows: [["Name"], ["Ann Lark"]] }]);
  const shared = over(file, {
    // A formula's words may be in the list too.
    "/xl/worksheets/sheet1.xml": (xml) => xml.replace(/<c r="A2"[^>]*>.*?<\/c>/u, '<c r="A2" t="s"><f>A1</f><v>1</v></c>'),
    "/xl/sharedStrings.xml": `<sst ${MAIN} count="1" uniqueCount="2"><si><t>Karl Wren</t></si><si><t>Ann Lark</t></si></sst>`,
  });
  expect(partsOf(shared).get("/xl/sharedStrings.xml")).toContain("Karl Wren");
  expect(await of(shared, "left_in_file")).toMatchObject([{ text: "Karl Wren", in: "its list of strings", count: 1 }]);
});

test("a pivot table's copy of its rows is told where a word in it is in no cell any more", async () => {
  const pivot = (words: string): Uint8Array =>
    over(book([{ name: "Crew", rows: [["Name", "Days"], ["Ann Lark", 3], ["Tove Berg", 4]] }, { name: "Sum", rows: [["Row Labels"], ["Ann Lark"], ["Tove Berg"]] }]), {
      "/xl/worksheets/_rels/sheet2.xml.rels": related(`<Relationship Id="rId1" Type="${OFFICE}/pivotTable" Target="../pivotTables/pivotTable1.xml"/>`),
      "/xl/pivotTables/pivotTable1.xml": `<pivotTableDefinition ${MAIN} name="Days" cacheId="1"><location ref="A1:A3" firstHeaderRow="1" firstDataRow="1" firstDataCol="1"/></pivotTableDefinition>`,
      "/xl/pivotTables/_rels/pivotTable1.xml.rels": related(`<Relationship Id="rId1" Type="${OFFICE}/pivotCacheDefinition" Target="../pivotCache/pivotCacheDefinition1.xml"/>`),
      "/xl/pivotCache/pivotCacheDefinition1.xml": `<pivotCacheDefinition ${MAIN}><cacheSource type="worksheet"><worksheetSource ref="A1:B3" sheet="Crew"/></cacheSource><cacheFields count="1"><cacheField name="Name"><sharedItems>${words}</sharedItems></cacheField></cacheFields></pivotCacheDefinition>`,
      "/xl/workbook.xml": (xml) => xml.replace("</workbook>", '<pivotCaches><pivotCache cacheId="1" r:id="rIdP"/></pivotCaches></workbook>'),
      "/xl/_rels/workbook.xml.rels": related(`<Relationship Id="rIdP" Type="${OFFICE}/pivotCacheDefinition" Target="pivotCache/pivotCacheDefinition1.xml"/>`),
    });
  expect(await of(pivot('<s v="Ann Lark"/><s v="Karl Wren"/>'), "left_in_file")).toMatchObject([{ text: "Karl Wren", in: "a pivot table", lines: ["Sum!A1:A3"] }]);
  expect(await of(pivot('<s v="Ann Lark"/><s v="Tove Berg"/>'), "left_in_file")).toEqual([]);
});

test("a plain workbook holds nothing of the kind", async () => {
  const r = await check(book([{ name: "Fees", rows: [["Boat", "Fee"], ["Gig", 27]] }]));
  expect(r.ok && r.holds.filter((h) => h.kind !== "name" && h.kind !== "property")).toEqual([]);
});
