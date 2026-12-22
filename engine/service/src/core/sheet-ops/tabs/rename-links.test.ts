// A renamed sheet's new name goes in every place that names it, whatever quotes the old and the new name need: a cell's
// link, the link of a shape, a formula, a defined name, a print area, a rule, a list, a sparkline and a chart. A name of
// letters and digits that Excel would read as a cell, a row or a column takes quotes too, as in 'Q1'!A1 and 'C'!A1.
import { describe, expect, test } from "vitest";
import { CT, NS, SPARKLINE, X14_CF, extLst } from "../../refs/parts/parts.fixture.ts";
import { row, sheetData } from "../../refs/refs.fixture.ts";
import { book, type Book } from "../ops.fixture.ts";
import { rename, tabbed, xmlOf } from "./tabs.fixture.ts";

/** A name as a formula writes it. */
const NAMES: Readonly<Record<string, string>> = {
  Moorings: "Moorings",
  "Berth list": "'Berth list'",
  "Berths '31": "'Berths ''31'",
  "Rope & Tar": "'Rope & Tar'",
  Q1: "'Q1'",
  R2D2: "'R2D2'",
  C: "'C'",
  "2031": "'2031'",
  "v1.2": "v1.2",
  Quai_Ost: "Quai_Ost",
  Rates: "Rates",
  Cost2031: "Cost2031",
};

const xml = (s: string): string => s.replaceAll("&", "&amp;").replaceAll("<", "&lt;").replaceAll('"', "&quot;");

interface Links {
  /** The places the cells A1, A2 and on link to. */
  readonly cells: readonly string[];
  /** The target of a shape's link as the file holds it. */
  readonly shape?: string;
}

/** Sheet `name` and "Quay", which names it from every kind of place a sheet's name can stand in. */
function quay(name: string, links: Links): Book {
  const n = xml(NAMES[name] ?? name);
  const cells = links.cells.map((at, k) => `<hyperlink ref="A${k + 1}" location="${xml(at)}"/>`).join("");
  const body =
    sheetData(row(1, [["A1", `<f>SUM(${n}!B2:B4)</f><v>0</v>`]])) +
    `<conditionalFormatting sqref="A1"><cfRule type="expression" priority="1"><formula>${n}!$B$2&gt;1</formula></cfRule></conditionalFormatting>` +
    `<dataValidations count="1"><dataValidation type="list" sqref="B1"><formula1>${n}!$A$2:$A$4</formula1></dataValidation></dataValidations>` +
    `<hyperlinks>${cells}</hyperlinks><drawing r:id="rIdD"/>` +
    extLst(X14_CF("C1", `${n}!$B$3&gt;5`), SPARKLINE("D1", `${n}!B2:B4`));
  const shape =
    '<xdr:twoCellAnchor><xdr:sp textlink=""><xdr:nvSpPr><xdr:cNvPr id="2" name="Buoy"/></xdr:nvSpPr></xdr:sp><xdr:clientData/></xdr:twoCellAnchor>';
  return book({
    sheets: [
      { name, body: sheetData(row(2, [["B2", "<v>4</v>"]])) },
      { name: "Quay", body, rels: [{ id: "rIdD", type: "drawing", target: "../drawings/drawing1.xml" }] },
    ],
    names: `<definedName name="_xlnm.Print_Area" localSheetId="0">${n}!$A$1:$B$4</definedName><definedName name="Loads">${n}!$B$2:$B$4</definedName>`,
    parts: {
      "xl/drawings/drawing1.xml": {
        contentType: `${CT}.drawing+xml`,
        text: `<xdr:wsDr xmlns:xdr="${NS.xdr}">${shape}</xdr:wsDr>`,
        rels: [
          { id: "rIdC", type: "chart", target: "../charts/chart1.xml" },
          ...(links.shape === undefined ? [] : [{ id: "rIdL", type: "hyperlink", target: links.shape }]),
        ],
      },
      "xl/charts/chart1.xml": {
        contentType: `${CT}.drawingml.chart+xml`,
        text: `<c:chartSpace xmlns:c="${NS.c}"><c:chart><c:plotArea><c:barChart><c:ser><c:val><c:numRef><c:f>${n}!$B$2:$B$4</c:f></c:numRef></c:val></c:ser></c:barChart></c:plotArea></c:chart></c:chartSpace>`,
      },
    },
  });
}

const decoded = (s: string): string => s.replaceAll("&quot;", '"').replaceAll("&gt;", ">").replaceAll("&lt;", "<").replaceAll("&apos;", "'").replaceAll("&amp;", "&");

/** Every text of the saved parts that names a sheet's cells, in the order of the parts. */
function places(b: Book): string[] {
  const found = (part: string): string[] =>
    [...(xmlOf(b, part) ?? "").matchAll(/<(?:\w+:)?(?:f|formula|formula1|definedName)\b[^>]*>([^<]*!)|location="([^"]*!)/gu)].map((m) =>
      decoded(m[1] ?? m[2] ?? ""),
    );
  return ["/xl/workbook.xml", "/xl/worksheets/sheet2.xml", "/xl/charts/chart1.xml"].flatMap(found);
}

const targetOf = (b: Book): string | undefined =>
  decoded(/Target="(#[^"]*)"/u.exec(xmlOf(b, "/xl/drawings/_rels/drawing1.xml.rels") ?? "")?.[1] ?? "");

describe("a sheet renamed", () => {
  const pairs = Object.keys(NAMES).flatMap((from) =>
    ["Berths '31", "Moorings", "C"].filter((to) => to !== from).map((to) => [from, to] as const),
  );
  test.each(pairs)("%s to %s is named so in every place", async (from, to) => {
    const was = NAMES[from] ?? "";
    const now = NAMES[to] ?? "";
    const links = { cells: [`${was}!A1`, `${was}!B2:B4`], shape: `#${was}!A1` };
    const b = await tabbed(quay(from, links), [rename(1, to)]);
    const got = places(b);
    expect(got).toHaveLength(10);
    expect(new Set(got.map((t) => t.replace("SUM(", "")))).toEqual(new Set([`${now}!`]));
    expect(targetOf(b)).toBe(`#${now.replaceAll(" ", "%20")}!A1`);
  });

  test.each(Object.keys(NAMES))("to %s is written as Excel writes the name", async (to) => {
    const b = await tabbed(quay("Slip", { cells: ["Slip!A1"] }), [rename(1, to)]);
    expect(places(b).at(2)).toBe(`SUM(${NAMES[to] ?? ""}!`);
  });

  test("a link that leaves off the quotes or starts with # follows, and one to another place stays", async () => {
    const cells = ["Berth list!A1", "#'Berth list'!A2", "Quay!A1", "Loads", "'berth list'!A3", "[Tides.xlsx]Berth list!A1"];
    const b = await tabbed(quay("Berth list", { cells, shape: "#'Berth%20list'!B2" }), [rename(1, "Slip 9")]);
    const sheet = xmlOf(b, "/xl/worksheets/sheet2.xml") ?? "";
    expect([...sheet.matchAll(/location="([^"]*)"/gu)].map((m) => decoded(m[1] ?? ""))).toEqual([
      "'Slip 9'!A1",
      "#'Slip 9'!A2",
      "Quay!A1",
      "Loads",
      "'Slip 9'!A3",
      "[Tides.xlsx]Berth list!A1",
    ]);
    expect(targetOf(b)).toBe("#'Slip%209'!B2");
  });
});
