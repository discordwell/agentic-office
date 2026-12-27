// ao check on what a workbook keeps past its cells or in parts of its own, and that a program which does not know it
// leaves out as it saves: a logo in the page header, a picture behind the cells and one in a cell, check boxes, ranges
// left open under a protection, a connection to its data, and words of a cell with a look of their own.
import { readFileSync } from "node:fs";
import { afterEach, expect, it } from "vitest";
import { XSheet, type XCell } from "@agentic-office/bench/generator/xlsx";
import { CONTENT_TYPES_PART, DEFAULT_LIMITS, openPackage, packagePart, replaceParts, savePackage } from "@agentic-office/service/core/opc";
import type { PartName } from "@agentic-office/types";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies, written } from "./testing/files.ts";
import { framedSquarePng } from "./testing/png.ts";

afterEach(removeCopies);

/** Sheet "Boats": three of them, with `more` cells beside. */
function boats(...more: readonly (readonly [row: number, col: number, XCell])[]): string {
  const s = new XSheet("Boats");
  s.cols.push({ min: 1, max: 6, width: 22 });
  s.line(1, 1, [{ v: "Boat" }, { v: "Berth" }, { v: "Afloat" }]);
  for (const [k, name] of ["Teal", "Wigeon", "Pochard"].entries()) s.line(k + 2, 1, [{ v: name }, { v: 4 + k }, { v: k !== 1 }]);
  for (const [row, col, c] of more) s.put(row, col, c);
  return bookFile("Boats.xlsx", [s]);
}

const HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
const [SHEET, SHEET_RELS, BOOK_RELS, STYLES] = ["/xl/worksheets/sheet1.xml", "/xl/worksheets/_rels/sheet1.xml.rels", "/xl/_rels/workbook.xml.rels", "/xl/styles.xml"];
const OFFICE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const RICH = "http://schemas.microsoft.com/office/spreadsheetml/2017/richdata";
const rels = (type: string, target: string): string => `${HEAD}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${type}" Target="${target}"/></Relationships>`;
/** One more line in a list of relationships. */
const leads = (id: string, type: string, target: string) => (t: string): string => t.replace("</Relationships>", `<Relationship Id="${id}" Type="${type}" Target="${target}"/></Relationships>`);

/** The file with parts more, and with parts it has worked over. */
function withParts(file: string, more: Readonly<Record<string, string | Uint8Array>>, over: Readonly<Record<string, (text: string) => string>>): string {
  const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["spreadsheet"]);
  if (!opened.ok) throw new Error(opened.refusal.detail);
  const types = '<Default Extension="png" ContentType="image/png"/><Default Extension="vml" ContentType="application/vnd.openxmlformats-officedocument.vmlDrawing"/>';
  const all = { ...over, [CONTENT_TYPES_PART]: (t: string) => t.replace(/(<Types\b[^>]*>)/u, `$1${types}`) };
  const made = replaceParts(opened.doc, [
    ...Object.entries(more).map(([part, x]) => (typeof x === "string" ? { part: part as PartName, text: x } : { part: part as PartName, bytes: x })),
    ...Object.entries(all).map(([part, edit]) => ({ part: part as PartName, text: edit(packagePart(opened.doc, part as PartName)?.xml?.text ?? "") })),
  ]);
  if (!made.ok) throw new Error(made.refusal.detail);
  return written("Boats.xlsx", savePackage(made.doc));
}

async function gone(now: string, was: string): Promise<string[]> {
  const { text } = await runAo(["check", now, "--against", was], { PATH: "" });
  return text.split("\n").filter((l) => / gone|look of their own/u.test(l));
}
const LOGO = framedSquarePng(24, 4, 20);
/** Before the end of a sheet, where its last elements stand. */
const atEnd = (xml: string) => (t: string): string => t.replace(/<\/worksheet>/u, `${xml}</worksheet>`);
const LOCKED = '<sheetProtection sheet="1"/>';
const R = `xmlns:r="${OFFICE}"`;

it.each<[string, () => string, string]>([
  [
    "a logo in the page header",
    () =>
      withParts(boats(), {
        "/xl/media/image1.png": LOGO,
        "/xl/drawings/vmlDrawing1.vml": `<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office"><v:shape id="LH" type="#_x0000_t75" style="width:15pt;height:15pt"><v:imagedata o:relid="rId1" o:title="logo"/></v:shape></xml>`,
        "/xl/drawings/_rels/vmlDrawing1.vml.rels": rels(`${OFFICE}/image`, "../media/image1.png"),
        [SHEET_RELS]: rels(`${OFFICE}/vmlDrawing`, "../drawings/vmlDrawing1.vml"),
      }, { [SHEET]: atEnd(`<headerFooter><oddHeader>&amp;L&amp;G&amp;CBoats</oddHeader></headerFooter><legacyDrawingHF ${R} r:id="rId1"/>`) }),
    "the picture in its page header is gone.",
  ],
  [
    "a picture behind the cells",
    () => withParts(boats(), { "/xl/media/image1.png": LOGO, [SHEET_RELS]: rels(`${OFFICE}/image`, "../media/image1.png") }, { [SHEET]: atEnd(`<picture ${R} r:id="rId1"/>`) }),
    "the picture behind its cells is gone.",
  ],
  [
    "a range left open under the protection",
    () => withParts(boats(), {}, { [SHEET]: (t) => t.replace("</sheetData>", `</sheetData>${LOCKED}<protectedRanges><protectedRange sqref="B2:B4" name="Berths"/></protectedRanges>`) }),
    'the range open to typing under its protection "Berths" on B2:B4 is gone.',
  ],
  [
    "check boxes in cells",
    () =>
      withParts(boats(), { "/xl/featurePropertyBag/featurePropertyBag.xml": `${HEAD}<FeaturePropertyBags xmlns="http://schemas.microsoft.com/office/spreadsheetml/2022/featurepropertybag"></FeaturePropertyBags>` }, {
        [BOOK_RELS]: leads("rIdBag", "http://schemas.microsoft.com/office/2022/11/relationships/FeaturePropertyBag", "featurePropertyBag/featurePropertyBag.xml"),
        // The first format, which every cell here has.
        [STYLES]: (t) => t.replace(/(<cellXfs\b[^>]*>\s*)<xf\b[^>]*?(?:\/>|>[\s\S]*?<\/xf>)/u, '$1<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"><extLst><ext uri="{C7286773-470A-42A8-94C5-96B5CB345126}" xmlns:xfpb="http://schemas.microsoft.com/office/spreadsheetml/2022/featurepropertybag"><xfpb:xfComplement i="0"/></ext></extLst></xf>'),
      }),
    "the check boxes on A1:C4 are gone.",
  ],
  [
    "a connection to its data, but not one marked as deleted",
    () =>
      withParts(boats(), { "/xl/connections.xml": `${HEAD}<connections xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><connection id="1" name="Query - Berths" type="5" refreshedVersion="8" background="1"/><connection id="2" name="Query - Old" type="5" refreshedVersion="8" deleted="1"/></connections>` }, {
        [BOOK_RELS]: leads("rIdData", `${OFFICE}/connections`, "connections.xml"),
      }),
    'the connection to its data "Query - Berths" is gone.',
  ],
])("names %s", async (_, was, line) => {
  const old = was();
  const plain = line.includes("protection") ? withParts(boats(), {}, { [SHEET]: (t) => t.replace("</sheetData>", `</sheetData>${LOCKED}`) }) : boats();
  expect(await gone(plain, old)).toEqual([expect.stringContaining(`: ${line}`)]);
  expect(await gone(was(), old)).toEqual([]);
});

/** The boats with a value in D3 that a part of its own holds, of `kind`, as Excel writes a picture placed in the cell. */
const holding = (kind: string): string =>
  withParts(boats([3, 4, { v: "x" }]), {
    "/xl/media/image1.png": LOGO,
    "/xl/metadata.xml": `${HEAD}<metadata xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:xlrd="${RICH}"><metadataTypes count="1"><metadataType name="XLRICHVALUE" minSupportedVersion="120000"/></metadataTypes><futureMetadata name="XLRICHVALUE" count="1"><bk><extLst><ext uri="{3e2802c4-a4d2-4d8b-9148-e3be6c30e623}"><xlrd:rvb i="0"/></ext></extLst></bk></futureMetadata><valueMetadata count="1"><bk><rc t="1" v="0"/></bk></valueMetadata></metadata>`,
    "/xl/richData/rdrichvalue.xml": `${HEAD}<rvData xmlns="${RICH}" count="1"><rv s="0"><v>0</v><v>5</v></rv></rvData>`,
    "/xl/richData/rdrichvaluestructure.xml": `${HEAD}<rvStructures xmlns="${RICH}" count="1"><s t="${kind}"><k n="_rvRel:LocalImageIdentifier" t="i"/><k n="CalcOrigin" t="i"/></s></rvStructures>`,
    "/xl/richData/richValueRel.xml": `${HEAD}<richValueRels xmlns="http://schemas.microsoft.com/office/spreadsheetml/2022/richvaluerel" ${R}><rel r:id="rId1"/></richValueRels>`,
    "/xl/richData/_rels/richValueRel.xml.rels": rels(`${OFFICE}/image`, "../media/image1.png"),
  }, {
    [BOOK_RELS]: (t) => [["rIdA", `${OFFICE}/sheetMetadata`, "metadata.xml"], ["rIdB", "http://schemas.microsoft.com/office/2022/10/relationships/richValueRel", "richData/richValueRel.xml"], ["rIdC", "http://schemas.microsoft.com/office/2017/06/relationships/rdRichValue", "richData/rdrichvalue.xml"], ["rIdD", "http://schemas.microsoft.com/office/2017/06/relationships/rdRichValueStructure", "richData/rdrichvaluestructure.xml"]].reduce((x, [id = "", type = "", target = ""]) => leads(id, type, target)(x), t),
    [SHEET]: (t) => t.replace(/<c r="D3"[\s\S]*?<\/c>/u, '<c r="D3" t="e" vm="1"><v>#VALUE!</v></c>'),
  });

it("names a picture placed in a cell, which shows #VALUE! without its parts, unless the row went with it", async () => {
  const was = holding("_localImage");
  expect(await gone(boats([3, 4, { v: "#VALUE!" }]), was)).toEqual([expect.stringContaining("the picture in D3 is gone.")]);
  expect(await gone(was, was)).toEqual([]);
});

it("calls no picture placed in a cell and no stock an error, though the file holds #VALUE! there for programs that do not know them", async () => {
  const errors = async (file: string): Promise<string[]> => (await runAo(["check", file], { PATH: "" })).text.split("\n").filter((l) => l.includes("in place of a value"));
  expect(await errors(holding("_localImage"))).toEqual([]);
  expect(await errors(holding("_linkedentitycore"))).toEqual([]);
  expect(await errors(holding("_error"))).toEqual([expect.stringContaining('sheet "Boats", D3: shows #VALUE! in place of a value')]);
});

it("names words that had a look of their own in a cell, and none where the text is another or keeps one", async () => {
  const note = "Haul out twice a year";
  const was = (): string => boats([6, 1, { runs: [{ text: "Haul out " }, { text: "twice", bold: true }, { text: " a year" }] }], [7, 1, { runs: [{ text: "Keep dry", italic: true }, { text: " below" }] }]);
  expect(await gone(boats([6, 1, { v: note }], [7, 1, { v: "Keep dry below" }]), was())).toEqual([
    '- sheet "Boats", A6 to A7: words of the text had a look of their own, and all of it has one look now: "twice" in A6 was bold, "Keep dry" in A7 was italic. Give them back as they were (openpyxl keeps them where it opens the file with load_workbook(path, rich_text=True)).',
  ]);
  expect(await gone(boats([6, 1, { v: "Haul out once a year" }]), was())).toEqual([]);
  expect(await gone(was(), was())).toEqual([]);
});

it("says nothing of a look taken off the words of one cell where another cell keeps its own", async () => {
  const twice = { runs: [{ text: "Haul out " }, { text: "twice", bold: true }, { text: " a year" }] };
  const was = boats([6, 1, twice], [7, 1, { runs: [{ text: "Keep dry", italic: true }, { text: " below" }] }]);
  expect(await gone(boats([6, 1, twice], [7, 1, { v: "Keep dry below" }]), was)).toEqual([]);
});

it("takes no text that stood there in one look for the one that went with its look", async () => {
  const dry = { runs: [{ text: "Keep dry", italic: true }, { text: " below" }] };
  expect(await gone(boats([7, 1, { v: "Keep dry below" }]), boats([7, 1, { v: "Keep dry below" }], [9, 2, dry]))).toEqual([]);
  expect(await gone(boats([7, 1, { v: "Keep dry below" }]), boats([9, 2, dry]))).toEqual([expect.stringContaining('A7: words of the text had a look of their own, and all of it has one look now: "Keep dry" was italic')]);
});

it("names a header that is gone by its words, without the codes of its look", async () => {
  const head = atEnd('<headerFooter><oddHeader>&amp;L&amp;&quot;Aptos,Bold&quot;&amp;12The Heron Rowers&amp;R&amp;&quot;Aptos&quot;Page &amp;P</oddHeader></headerFooter>');
  expect(await gone(boats(), withParts(boats(), {}, { [SHEET]: head }))).toEqual([expect.stringContaining('the header "The Heron Rowers · Page &P" is gone')]);
});

it("takes a number format that the file leaves empty for none", async () => {
  const empty = (t: string): string => t.replace(/(<styleSheet\b[^>]*>)(?:<numFmts\b.*?<\/numFmts>)?/su, '$1<numFmts count="1"><numFmt numFmtId="0" formatCode=""/></numFmts>');
  const was = withParts(boats(), {}, { [STYLES]: empty });
  expect((await runAo(["check", boats(), "--against", was], { PATH: "" })).text).not.toContain("number format");
});

it("names a name that is gone, and none that Office gave by itself to what was copied", async () => {
  const named = (...names: readonly string[]): string => {
    const s = new XSheet("Loads");
    s.line(1, 1, [{ v: "Boat" }, { v: "Loads" }]);
    s.line(2, 1, [{ v: "Gig" }, { v: 28 }]);
    return bookFile("Loads.xlsx", [s], names.map((name) => ({ name, formula: "Loads!$B$2" })));
  };
  const { text } = await runAo(["check", named(), "--against", named("GigLoads", "OLE_LINK2", "__DdeLink__12_345")], { PATH: "" });
  expect(text.split("\n").filter((l) => l.includes("name"))).toEqual([expect.stringMatching(/the defined name "GigLoads" is gone/u)]);
});
