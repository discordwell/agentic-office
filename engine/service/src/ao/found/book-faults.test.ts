// What ao check says of a finished workbook: each fault once, with a workbook that shows it and one that does not.
import { expect, test } from "vitest";
import { bookBytes, row, sheetData, type BookSpec, type PartSpec, type SheetSpec } from "../../core/sml/fixtures/book.fixture.ts";
import { modelOf } from "../../folder/xlsx/index.ts";
import { bookFaults } from "./book-faults.ts";
import { faultSaid } from "./fault.ts";

const words = (ref: string, text: string, style = 0): readonly [string, string, string] => [ref, `<is><t>${text}</t></is>`, `t="inlineStr" s="${style}"`];
const figure = (ref: string, value: number, style = 0): readonly [string, string, string] => [ref, `<v>${value}</v>`, `s="${style}"`];
const sum = (ref: string, formula: string, value = ""): readonly [string, string, string] => [ref, `<f>${formula}</f>${value === "" ? "" : `<v>${value}</v>`}`, value.startsWith("#") ? 't="e"' : ""];
const width = (col: number, wide: number): string => `<cols><col min="${col}" max="${col}" width="${wide}" customWidth="1"/></cols>`;

/** Style 1: money in full, 2: wrapped. */
const STYLES =
  '<numFmts count="1"><numFmt numFmtId="170" formatCode="#,##0.00"/></numFmts><fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts><fills count="1"><fill><patternFill patternType="none"/></fill></fills><borders count="1"><border/></borders><cellStyleXfs count="1"><xf/></cellStyleXfs><cellXfs count="3"><xf xfId="0"/><xf numFmtId="170" xfId="0" applyNumberFormat="1"/><xf xfId="0" applyAlignment="1"><alignment wrapText="1" vertical="top"/></xf></cellXfs>';
const moor = (body: string, more: Partial<SheetSpec> = {}, parts: Readonly<Record<string, PartSpec>> = {}): BookSpec => ({ sheets: [{ name: "Moorings", body, ...more }], styles: STYLES, parts });

const NOTE = "The harbour office holds the key to this berth, and it is lent for one tide at a time. Bring the slip that the warden signed, and hang the key back on its hook before the gate is shut for the night.";
const VML = "application/vnd.openxmlformats-officedocument.vmlDrawing";
function noted(pixels: number): BookSpec {
  const shape = `<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:x="urn:schemas-microsoft-com:office:excel"><v:shape id="n1" type="#t" style="width:${pixels}px;height:${pixels}px"><x:ClientData ObjectType="Note"><x:Row>1</x:Row><x:Column>0</x:Column></x:ClientData></v:shape></xml>`;
  const comments = `<comments xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><authors><author>Wren</author></authors><commentList><comment ref="A2" authorId="0"><text><r><t>${NOTE}</t></r></text></comment></commentList></comments>`;
  return moor(`${sheetData(row(2, [words("A2", "Slip 4")]))}<legacyDrawing r:id="v"/>`, { rels: [{ id: "v", type: "vmlDrawing", target: "../drawings/v1.vml" }, { id: "c", type: "comments", target: "../comments1.xml" }] }, {
    "xl/drawings/v1.vml": { contentType: VML, text: shape },
    "xl/comments1.xml": { contentType: "application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml", text: comments },
  });
}

/** A chart from row 1 to 10 and from column `from`, counted from 0, on beside a list in A and B. */
function charted(from: number, last = "Smew"): BookSpec {
  const [draw, chart, main] = ["http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing", "http://schemas.openxmlformats.org/drawingml/2006/chart", "http://schemas.openxmlformats.org/drawingml/2006/main"];
  const place = (tag: string, col: number, r: number): string => `<xdr:${tag}><xdr:col>${col}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${r}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:${tag}>`;
  const drawing = `<xdr:wsDr xmlns:xdr="${draw}" xmlns:a="${main}"><xdr:twoCellAnchor>${place("from", from, 0)}${place("to", from + 5, 10)}<xdr:graphicFrame><xdr:nvGraphicFramePr><xdr:cNvPr id="2" name="Chart 1"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm><a:graphic><a:graphicData uri="${chart}"><c:chart xmlns:c="${chart}" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="r1"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor></xdr:wsDr>`;
  const drawn = `<c:chartSpace xmlns:c="${chart}" xmlns:a="${main}"><c:chart><c:title><c:tx><c:rich><a:bodyPr/><a:p><a:r><a:t>Nights</a:t></a:r></a:p></c:rich></c:tx></c:title><c:plotArea><c:barChart><c:barDir val="col"/><c:ser><c:idx val="0"/><c:order val="0"/><c:val><c:numRef><c:f>Moorings!$B$1:$B$3</c:f></c:numRef></c:val></c:ser></c:barChart></c:plotArea></c:chart></c:chartSpace>`;
  const rows = sheetData(...["Heron", "Teal", last].map((name, k) => row(k + 1, [words(`A${k + 1}`, name), ...(name === LONG ? [] : [figure(`B${k + 1}`, k + 2)])])));
  return moor(`${rows}<drawing r:id="d"/>`, { rels: [{ id: "d", type: "drawing", target: "../drawings/drawing1.xml" }] }, {
    "xl/drawings/drawing1.xml": { contentType: "application/vnd.openxmlformats-officedocument.drawing+xml", text: drawing, rels: [{ id: "r1", type: "chart", target: "../charts/chart1.xml" }] },
    "xl/charts/chart1.xml": { contentType: "application/vnd.openxmlformats-officedocument.drawingml.chart+xml", text: drawn },
  });
}

const LONG = "Mooring lines are doubled when the wind goes north of west";
const cut = (beside: boolean): BookSpec => moor(`${width(1, 12)}${sheetData(row(1, [words("A1", "Boat"), words("B1", "Berth")]), row(2, [words("A2", LONG), ...(beside ? [figure("B2", 4)] : [])]))}`);
const merged = (wide: number): BookSpec => moor(`${width(1, wide)}${sheetData(row(2, [words("A2", LONG), words("C2", "Teal")]))}<mergeCells count="1"><mergeCell ref="A2:B2"/></mergeCells>`);
const lined = (points: number): BookSpec => moor(`${width(1, 20)}${sheetData(row(2, [words("A2", LONG, 2)], `ht="${points}" customHeight="1"`))}`);

const read = (spec: BookSpec) => {
  const book = modelOf(bookBytes(spec));
  if (typeof book === "string") throw new Error(book);
  return book;
};
const said = (now: BookSpec, was?: BookSpec): string[] => bookFaults(read(now), was === undefined ? null : read(was)).map(faultSaid);

const FAULTS: readonly (readonly [what: string, wrong: BookSpec, right: BookSpec, said: string])[] = [
  ["an error, first where the others have it from", moor(sheetData(row(1, [figure("A1", 9), sum("C1", "A1/B1", "#DIV/0!"), sum("D1", "C1*2", "#DIV/0!")]))), moor(sheetData(row(1, [figure("A1", 9), figure("B1", 3), sum("C1", "A1/B1", "3")]))), "sheet \"Moorings\", C1, D1: show #DIV/0! in place of a value, as Moorings!B1 is empty. Fill Moorings!B1, or mend the formula of C1, `=A1/B1`."],
  ["a figure that shows as ###", moor(`${width(2, 6)}${sheetData(row(1, [words("A1", "Dues"), figure("B1", 1234567.5, 1)]))}`), moor(`${width(2, 14)}${sheetData(row(1, [words("A1", "Dues"), figure("B1", 1234567.5, 1)]))}`), "sheet \"Moorings\", B1: shows ###, not its value. Width 13 shows it (it is 6): set that width on B."],
  ["a text cut off by the next cell", cut(true), cut(false), "sheet \"Moorings\", A2: shows its text cut off by the next cell. Width 51 shows it whole (it is 12): set that width on A."],
  ["a text cut off by the cells it is merged over", merged(12), merged(60), "sheet \"Moorings\", A2: shows its text cut off: it is about 52.4 wide, and A:B, over which it is merged, 21.1 together. Wrap it and make row 2 45 points high."],
  ["a row too low for its text", lined(15), lined(60), "sheet \"Moorings\", A2: its row is too low for the text, which shows 1 of its 3 lines. Make row 2 60 points high, or take the height off, so that Excel fits it."],
  ["a note that its box cuts off", noted(80), noted(300), "sheet \"Moorings\", A2: the note's box of 80 by 80 pixels ends before its words do. Give it a box that holds it (openpyxl, before the save: comment.width, comment.height = 300, 90)."],
  ["a chart over filled cells", charted(1), charted(3), "sheet \"Moorings\", chart 1 \"Nights\": it is drawn over 3 filled cells in B1:B3, its own figures among them. Move it clear of them: at D1 nothing stands."],
  ["a text that runs on under a chart", charted(3, LONG), charted(9, LONG), "sheet \"Moorings\", chart 1 \"Nights\": the text in A3 (\"Mooring lines are doubled when the wind goes no…\") runs on under it. Wrap it in the cells left of the chart, merged and with the row high enough, or move the chart clear of it."],
  ["formulas with no value stored", moor(sheetData(row(1, [figure("A1", 9), sum("B1", "A1*2")]))), moor(sheetData(row(1, [figure("A1", 9), sum("B1", "A1*2", "18")]))), "the workbook, Moorings!B1: the workbook's one formula holds no stored value: a preview, a phone or a program that does not calculate shows it empty, until Excel has saved the file. Run ao check on it with --values, which works them out and stores them."],
];

test("each fault of a finished workbook is said once, with its place and what mends it, and a workbook without it is passed over", () => {
  for (const [what, wrong, right, line] of FAULTS) expect([what, said(wrong), said(right)]).toEqual([what, [line], []]);
});

test("beside the workbook as it was only what is new is said, wherever a cell stands by now", () => {
  const at = (r: number, texts: readonly string[]): BookSpec => moor(`${width(1, 12)}${sheetData(...texts.map((t, k) => row(r + k, [words(`A${r + k}`, t), figure(`B${r + k}`, 4)])))}`);
  expect(said(at(5, [LONG]), at(2, [LONG]))).toEqual([]);
  expect(said(at(2, [`${LONG} again`]), at(2, [LONG]))).toEqual([]);
  expect(said(at(5, [LONG, "The warden keeps a list of the boats"]), at(2, [LONG]))).toEqual(['sheet "Moorings", A6: shows its text cut off by the next cell. Width 31 shows it whole (it is 12): set that width on A, or wrap it.']);
});
