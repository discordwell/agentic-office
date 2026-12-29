// Rows written as few programs write them, which are read by their tokens, say what the same rows written plainly say.
import { expect, test } from "vitest";
import { readWorkbook, type CellModel } from "./index.ts";
import { openBook } from "./fixtures/book.fixture.ts";

const PLAIN = [
  '<row r="1"><c r="A1" t="inlineStr"><is><t>Berth &amp; boat</t></is></c><c r="B1" t="str"><v>Zoë</v></c></row>',
  '<row r="2" ht="30" customHeight="1"><c r="A2" s="1"><v>4.5</v></c><c r="B2" t="b"><v>1</v></c><c r="C2" t="e"><v>#N/A</v></c><c r="D2"><f>A2*2</f><v>9</v></c></row>',
  '<row r="4"><c r="C4"><f t="shared" ref="C4:C5" si="0">A4+1</f><v>1</v></c></row>',
  '<row r="5"><c r="C5"><f t="shared" si="0"/><v>1</v></c></row>',
];
const ODD: Readonly<Record<string, readonly string[]>> = {
  "single quotes, attributes in another order, and room": [
    "<row r='1' ><c t='inlineStr' r='A1'><is><t>Berth &#38; boat</t></is></c><c t = 'str' r = 'B1'><v>Zo&#xEB;</v></c></row>",
    "\n  <row customHeight='true' ht='30' r='2'>\n<c s='1' r='A2'><v> 4.5 </v></c><c t='b' r='B2'><v>1</v></c><c t='e' r='C2'><v>#N/A</v></c><c r='D2'><f>A2*2</f><v>9.0</v></c></row>\n",
    PLAIN[2] ?? "",
    PLAIN[3] ?? "",
  ],
  "comments, a text in CDATA, and no addresses": [
    '<!-- Berths --><row><c t="inlineStr"><is><t><![CDATA[Berth & boat]]></t></is></c><c t="str"><v>Zoë</v></c></row>',
    '<row ht="30" customHeight="1"><!-- a > b --><c s="1"><v>4.5</v></c><c t="b"><v>1</v></c><c t="e"><v>#N/A</v></c><c><f>A2*2</f><v>9</v></c></row>',
    '<row r="4"><c r="C4"><f t="shared" ref="C4:C5" si="0">A4+1</f><v>1</v></c></row>',
    '<row><c r="C5"><f si="0" t="shared"></f><v>1</v></c></row>',
  ],
  "the later of two cells with one address, and rows and cells out of order": [
    PLAIN[3] ?? "",
    '<row r="1"><c r="B1" t="str"><v>Zoë</v></c><c r="A1" t="inlineStr"><is><t>Berth &amp; boat</t></is></c><c r="A1"><v>7</v></c></row>',
    PLAIN[1] ?? "",
    PLAIN[2] ?? "",
  ],
};
const STYLES = '<fonts count="1"><font/></fonts><fills count="1"><fill/></fills><borders count="1"><border/></borders><cellXfs count="2"><xf/><xf numFmtId="2" applyNumberFormat="1"/></cellXfs>';

function read(rows: readonly string[]): unknown {
  const r = readWorkbook(openBook({ sheets: [{ name: "S", body: `<sheetData>${rows.join("")}</sheetData>` }], styles: STYLES }));
  if (!r.ok) throw new Error(r.refusal.detail);
  const [s] = r.model.sheets;
  const said = (c: CellModel): unknown => [c.at, c.input, c.cached, c.xf, c.formula?.stored, c.formula?.storage];
  return [s?.used, [...(s?.rows ?? [])], [...(s?.heightsByHand ?? [])], s?.cells.rowNumbers().flatMap((row) => s.cells.row(row).map(said))];
}

test("they are read as the same rows written plainly are", () => {
  for (const [how, rows] of Object.entries(ODD)) expect([how, read(rows)]).toEqual([how, read(PLAIN)]);
});
