// A Word file with one chart of days by person, whose own workbook is embedded beside it, for tests.
import { writeXlsx, XSheet } from "@agentic-office/bench/generator/xlsx";
import { zip } from "../../../engine/service/src/core/opc/packages.fixture.ts";
import { written } from "./files.ts";

const XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';
const REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const DRAWING = "http://schemas.openxmlformats.org/drawingml/2006";
const OFFICE = "application/vnd.openxmlformats-officedocument";

type Days = readonly (readonly [name: string, days: number])[];

const rels = (kind: string, target: string): string =>
  `${XML}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL}/${kind}" Target="${target}"/></Relationships>`;

const points = (kind: "str" | "num", ref: string, values: readonly (string | number)[]): string =>
  `<c:${kind}Ref><c:f>${ref}</c:f><c:${kind}Cache><c:ptCount val="${values.length}"/>${values.map((v, i) => `<c:pt idx="${i}"><c:v>${v}</c:v></c:pt>`).join("")}</c:${kind}Cache></c:${kind}Ref>`;

/** `name`: its chart draws `shown` from row `from` of its workbook, which holds `held` from row 2. */
export function chartWord(name: string, shown: Days, held: Days, from = 2): string {
  const sheet = new XSheet("Sheet1");
  sheet.line(1, 2, [{ v: "Days" }]);
  held.forEach(([who, days], i) => sheet.line(i + 2, 1, [{ v: who }, { v: days }]));
  const to = from + shown.length - 1;
  const series = `<c:ser><c:idx val="0"/><c:order val="0"/><c:tx>${points("str", "Sheet1!$B$1", ["Days"])}</c:tx><c:cat>${points("str", `Sheet1!$A$${from}:$A$${to}`, shown.map(([who]) => who))}</c:cat><c:val>${points("num", `Sheet1!$B$${from}:$B$${to}`, shown.map(([, days]) => days))}</c:val></c:ser>`;
  return written(
    name,
    zip({
      "[Content_Types].xml": `${XML}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xlsx" ContentType="${OFFICE}.spreadsheetml.sheet"/><Override PartName="/word/document.xml" ContentType="${OFFICE}.wordprocessingml.document.main+xml"/><Override PartName="/word/charts/chart1.xml" ContentType="${OFFICE}.drawingml.chart+xml"/></Types>`,
      "_rels/.rels": rels("officeDocument", "word/document.xml"),
      "word/document.xml": `${XML}<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="${REL}" xmlns:wp="${DRAWING}/wordprocessingDrawing" xmlns:a="${DRAWING}/main" xmlns:c="${DRAWING}/chart"><w:body><w:p><w:r><w:t>Days in the yard</w:t></w:r></w:p><w:p><w:r><w:drawing><wp:inline><wp:extent cx="3600000" cy="1800000"/><wp:docPr id="1" name="Chart 1"/><a:graphic><a:graphicData uri="${DRAWING}/chart"><c:chart r:id="rId1"/></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p><w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="708" w:footer="708" w:gutter="0"/></w:sectPr></w:body></w:document>`,
      "word/_rels/document.xml.rels": rels("chart", "charts/chart1.xml"),
      "word/charts/chart1.xml": `${XML}<c:chartSpace xmlns:c="${DRAWING}/chart" xmlns:a="${DRAWING}/main" xmlns:r="${REL}"><c:chart><c:plotArea><c:layout/><c:barChart><c:barDir val="col"/><c:grouping val="clustered"/>${series}<c:axId val="1"/><c:axId val="2"/></c:barChart></c:plotArea></c:chart><c:externalData r:id="rId1"/></c:chartSpace>`,
      "word/charts/_rels/chart1.xml.rels": rels("package", "../embeddings/book1.xlsx"),
      "word/embeddings/book1.xlsx": writeXlsx({ title: "Days", sheets: [sheet], names: [], date1904: false }),
    }),
  );
}
