// A chart's date categories show dates, not serial numbers. A cache brought back to its cells holds what each cell
// shows, a date as its date.
import { describe, expect, test } from "vitest";
import type { CellAt, SheetKey } from "@agentic-office/types";
import { partXml } from "../opc/index.ts";
import { book, row, sheetData } from "./ops.fixture.ts";
import { refreshCaches } from "./chart-caches.ts";

const CT = "application/vnd.openxmlformats-officedocument";
const STYLES =
  '<numFmts count="1"><numFmt numFmtId="164" formatCode="mmm-yy"/></numFmts>' +
  '<fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>' +
  '<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>' +
  '<borders count="1"><border/></borders>' +
  '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>' +
  '<cellXfs count="2"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>' +
  '<xf numFmtId="164" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/></cellXfs>';
const CHART = "http://schemas.openxmlformats.org/drawingml/2006/chart";
const XDR = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing";
// 2025-12-01, 2026-01-01, 2026-02-01 as Excel's serial numbers.
const DATES = [45992, 46023, 46054];

const cache = (pts: readonly (string | number)[]): string =>
  `<c:ptCount val="${pts.length}"/>${pts.map((v, i) => `<c:pt idx="${i}"><c:v>${v}</c:v></c:pt>`).join("")}`;

/** A category axis and a value axis, neither stating a number format, as a chart a script wrote may have them. */
const AXES =
  '<c:axId val="10"/><c:axId val="20"/></c:lineChart><c:catAx><c:axId val="10"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="b"/><c:crossAx val="20"/></c:catAx><c:valAx><c:axId val="20"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="l"/><c:crossAx val="10"/></c:valAx>';

function trend(axes = "</c:lineChart>") {
  const chart = `<c:chartSpace xmlns:c="${CHART}"><c:chart><c:plotArea><c:lineChart><c:ser><c:idx val="0"/><c:order val="0"/><c:cat><c:strRef><c:f>Trend!$B$1:$D$1</c:f><c:strCache>${cache(DATES)}</c:strCache></c:strRef></c:cat><c:val><c:numRef><c:f>Trend!$B$2:$D$2</c:f><c:numCache><c:formatCode>General</c:formatCode>${cache([1, 2, 3])}</c:numCache></c:numRef></c:val></c:ser>${axes}</c:plotArea></c:chart></c:chartSpace>`;
  const anchor = `<xdr:twoCellAnchor><xdr:from><xdr:col>0</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>4</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>6</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>14</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to><xdr:graphicFrame><xdr:nvGraphicFramePr><xdr:cNvPr id="2" name="Chart 1"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm/><a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="${CHART}"><c:chart xmlns:c="${CHART}" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rIdC"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor>`;
  return book({
    styles: STYLES,
    sheets: [
      {
        name: "Trend",
        body: `${sheetData(
          row(
            1,
            DATES.map((d, i): [string, string, string] => [
              `${"BCD"[i] ?? ""}1`,
              `<v>${d}</v>`,
              's="1"',
            ]),
          ),
          row(
            2,
            [1, 2, 9].map((v, i): [string, string] => [`${"BCD"[i] ?? ""}2`, `<v>${v}</v>`]),
          ),
        )}<drawing r:id="rIdD"/>`,
        rels: [{ id: "rIdD", type: "drawing", target: "../drawings/drawing1.xml" }],
      },
    ],
    parts: {
      "xl/drawings/drawing1.xml": {
        contentType: `${CT}.drawing+xml`,
        text: `<xdr:wsDr xmlns:xdr="${XDR}">${anchor}</xdr:wsDr>`,
        rels: [{ id: "rIdC", type: "chart", target: "../charts/chart1.xml" }],
      },
      "xl/charts/chart1.xml": { contentType: `${CT}.drawingml.chart+xml`, text: chart },
    },
  });
}

describe("a chart's date categories", () => {
  test("a text cache brought back to its cells holds each date as the cell shows it, not its serial number", () => {
    const changed: CellAt[] = [{ sheet: 1 as SheetKey, row: 2, col: 4 }];
    const done = refreshCaches(trend(), changed);
    if (typeof done === "string") throw new Error(done);
    const r = partXml(done.book.doc, "/xl/charts/chart1.xml");
    const text = r !== undefined && r.ok ? r.xml.text : "";
    const str = /<c:strCache>(.*?)<\/c:strCache>/u.exec(text)?.[1] ?? "";
    expect([...str.matchAll(/<c:v>([^<]*)<\/c:v>/gu)].map((m) => m[1])).toEqual([
      "Dec-25",
      "Jan-26",
      "Feb-26",
    ]);
  });

  // Excel draws the categories from the cells, not the cache, and prints them in the axis's format, General when the
  // axis states none, so a text cache of dates alone still prints serial numbers.
  test("a category axis that states no format, written again, prints its categories in their cells' format", () => {
    const changed: CellAt[] = [{ sheet: 1 as SheetKey, row: 2, col: 4 }];
    const done = refreshCaches(trend(AXES), changed);
    if (typeof done === "string") throw new Error(done);
    const r = partXml(done.book.doc, "/xl/charts/chart1.xml");
    const text = r !== undefined && r.ok ? r.xml.text : "";
    const axis = (local: string): string =>
      new RegExp(`<c:${local}>(.*?)</c:${local}>`, "u").exec(text)?.[1] ?? "";
    expect({
      category:
        /<c:axPos val="b"\/><c:numFmt formatCode="mmm-yy" sourceLinked="1"\/><c:crossAx/u.test(
          axis("catAx"),
        ),
      value: axis("valAx").includes("numFmt"),
    }).toEqual({ category: true, value: false });
  });
});
