// Small Word files with charts for the tests, as Word packs them: a chart's part with its caches, and a workbook with the
// same figures in a table. And what of the two the tests read back.
import { CONTENT_TYPES_PART, DEFAULT_LIMITS, openPackage, packageParts, partBytes, partXml, replaceParts, savePackage, xlsxStarter, type PartEdit } from "@agentic-office/service/core";
import type { OpenDocument } from "@agentic-office/contracts";
import type { PartName } from "@agentic-office/types";
import { para, run, word } from "./word.ts";

type Points = readonly (number | null)[];
interface Series {
  readonly name: string;
  readonly values: Points;
  /** Drawn as a line on a second axis, beside columns. */
  readonly line?: true;
  /** What somebody typed as the label of its first point. */
  readonly label?: string;
}
export interface MadeChart {
  /** The local name of its plot's element; columns where it is left out. */
  readonly plot?: "barChart" | "lineChart" | "pieChart" | "scatterChart";
  /** Its own words; null for a title that Word words itself; left out for none. */
  readonly title?: string | null;
  /** Names, or a scatter's x values. */
  readonly categories: readonly (string | number)[];
  readonly series: readonly Series[];
  /** Where its figures come from: the workbook in the file, one outside it, which Word reads anew with "reloaded", or none. */
  readonly book?: "packed" | "linked" | "reloaded" | "none";
  /** Left out: its figures stand in a table, as in a workbook that Word makes. */
  readonly table?: false;
  /** More cells of its sheet, or others in the place of its figures', "=…" a formula with what it shows after a bar: "=1-B2|0.4". */
  readonly cells?: Readonly<Record<string, string | number>>;
}

const NS = {
  c: "http://schemas.openxmlformats.org/drawingml/2006/chart",
  a: "http://schemas.openxmlformats.org/drawingml/2006/main",
  r: "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
  wp: "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing",
};
const REL = "http://schemas.openxmlformats.org/package/2006/relationships";
const col = (i: number): string => "ABCDEFGH"[i] ?? "";

const pts = (points: readonly (string | number | null)[]): string =>
  `<c:ptCount val="${points.length}"/>${points.map((v, i) => (v === null ? "" : `<c:pt idx="${i}"><c:v>${v}</c:v></c:pt>`)).join("")}`;
const text = (ref: string, points: readonly (string | number)[]): string => `<c:strRef><c:f>${ref}</c:f><c:strCache>${pts(points)}</c:strCache></c:strRef>`;
const numbers = (ref: string, points: readonly (string | number | null)[]): string =>
  `<c:numRef><c:f>${ref}</c:f><c:numCache><c:formatCode>General</c:formatCode>${pts(points)}</c:numCache></c:numRef>`;

/** The part of a chart whose figures stand from A1 on. */
export function chartXml({ plot = "barChart", title, categories, series, book = "packed" }: MadeChart): string {
  const last = categories.length + 1;
  const across = `Sheet1!$A$2:$A$${last}`;
  const ser = (s: Series, i: number): string => {
    const fill = `<a:solidFill><a:schemeClr val="accent${i + 1}"/></a:solidFill>`;
    const values = `Sheet1!$${col(i + 1)}$2:$${col(i + 1)}$${last}`;
    const marker = `<c:marker><c:symbol val="circle"/><c:spPr>${fill}</c:spPr></c:marker>`;
    const look = plot === "scatterChart" ? `<c:spPr><a:ln w="19050"><a:noFill/></a:ln></c:spPr>${marker}` : `<c:spPr>${plot === "lineChart" || s.line ? `<a:ln w="28575">${fill}</a:ln>` : fill}</c:spPr>`;
    const label = s.label === undefined ? "" : `<c:dLbls><c:dLbl><c:idx val="0"/><c:tx><c:rich><a:bodyPr/><a:p><a:r><a:t>${s.label}</a:t></a:r></a:p></c:rich></c:tx><c:showVal val="1"/></c:dLbl><c:showVal val="0"/></c:dLbls>`;
    const data = plot === "scatterChart" ? `<c:xVal>${numbers(across, categories)}</c:xVal><c:yVal>${numbers(values, s.values)}</c:yVal>` : `<c:cat>${text(across, categories)}</c:cat><c:val>${numbers(values, s.values)}</c:val>`;
    return `<c:ser><c:idx val="${i}"/><c:order val="${i}"/><c:tx>${text(`Sheet1!$${col(i + 1)}$1`, [s.name])}</c:tx>${look}${label}${data}</c:ser>`;
  };
  const all = series.map((s, i) => ({ s, xml: ser(s, i) }));
  const drawn = (line: boolean): string => all.filter(({ s }) => (s.line === true) === line).map((x) => x.xml).join("");
  const axes = (a: number, end: string): string => `<c:axId val="${a}"/><c:axId val="${a + 1}"/>${end}`;
  const kinds = { barChart: '<c:barDir val="col"/><c:grouping val="clustered"/>', lineChart: '<c:grouping val="standard"/>', pieChart: '<c:varyColors val="1"/>', scatterChart: '<c:scatterStyle val="lineMarker"/>' };
  const second = drawn(true);
  const pair = (a: number, hidden: number): string => {
    const head = (id: number, at: string, off: number): string => `<c:axId val="${id}"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="${off}"/><c:axPos val="${at}"/>`;
    const first = plot === "scatterChart" ? "valAx" : "catAx";
    return `<c:${first}>${head(a, "b", hidden)}<c:crossAx val="${a + 1}"/></c:${first}><c:valAx>${head(a + 1, hidden === 1 ? "r" : "l", 0)}<c:crossAx val="${a}"/>${hidden === 1 ? '<c:crosses val="max"/>' : ""}</c:valAx>`;
  };
  const plots =
    `<c:${plot}>${kinds[plot]}${drawn(false)}${plot === "pieChart" ? "" : axes(1, "")}</c:${plot}>` +
    (second === "" ? "" : `<c:lineChart>${kinds.lineChart}${second}${axes(3, "")}</c:lineChart>`) +
    (plot === "pieChart" ? "" : pair(1, 0) + (second === "" ? "" : pair(3, 1)));
  const words = title === undefined ? "" : `<c:title>${title === null ? "" : `<c:tx><c:rich><a:bodyPr/><a:p><a:r><a:t>${title}</a:t></a:r></a:p></c:rich></c:tx>`}</c:title>`;
  const data = book === "none" ? "" : `<c:externalData r:id="rId1"><c:autoUpdate val="${book === "reloaded" ? 1 : 0}"/></c:externalData>`;
  return `<c:chartSpace xmlns:c="${NS.c}" xmlns:a="${NS.a}" xmlns:r="${NS.r}"><c:chart>${words}<c:autoTitleDeleted val="${title === undefined ? 1 : 0}"/><c:plotArea>${plots}</c:plotArea></c:chart>${data}</c:chartSpace>`;
}

function opened(bytes: Uint8Array, kind: "wordprocessing" | "spreadsheet" = "wordprocessing"): OpenDocument {
  const r = openPackage(bytes, DEFAULT_LIMITS, [kind]);
  if (!r.ok) throw new Error(r.refusal.detail);
  return r.doc;
}
const textOf = (doc: OpenDocument, part: string): string => {
  const read = partXml(doc, part);
  return read?.ok === true ? read.xml.text : "";
};
const adding = (doc: OpenDocument, part: string, more: string): PartEdit => {
  const was = textOf(doc, part);
  const at = was.lastIndexOf("</");
  return { part: part as PartName, text: `${was.slice(0, at)}${more}${was.slice(at)}` };
};
function saved(doc: OpenDocument, edits: readonly PartEdit[]): Uint8Array {
  const r = replaceParts(doc, edits);
  if (!r.ok) throw new Error(r.refusal.detail);
  return savePackage(r.doc);
}
const relations = (all: string): string => `<Relationships xmlns="${REL}">${all}</Relationships>`;
const related = (id: string, kind: string, target: string, more = ""): string => `<Relationship Id="${id}" Type="${NS.r}/${kind}" Target="${target}"${more}/>`;

/** The workbook of a chart: its figures in a table from A1, its values in a cell format of their own, and a second sheet. */
function bookOf({ categories, series, cells = {}, table: headed }: MadeChart): Uint8Array {
  const doc = opened(xlsxStarter(), "spreadsheet");
  const held = new Map<string, string | number | null>([
    ["A1", " "],
    ...categories.map((c, i) => [`A${i + 2}`, c] as const),
    ...series.flatMap((s, k) => [[`${col(k + 1)}1`, s.name] as const, ...s.values.map((v, i) => [`${col(k + 1)}${i + 2}`, v] as const)]),
    ...Object.entries(cells),
  ]);
  const cell = (at: string, v: string | number | null): string => {
    const [formula, shown] = typeof v === "string" && v.startsWith("=") ? v.slice(1).split("|") : [];
    const style = /^[B-H](?!1$)/u.test(at) ? ' s="1"' : "";
    if (formula !== undefined) return `<c r="${at}"${style}><f>${formula}</f><v>${shown}</v></c>`;
    return typeof v === "string" ? `<c r="${at}" t="inlineStr"><is><t xml:space="preserve">${v}</t></is></c>` : `<c r="${at}"${style}>${v === null ? "" : `<v>${v}</v>`}</c>`;
  };
  const rowOf = (at: string): number => Number(at.replace(/\D/gu, ""));
  const rows = [...Map.groupBy([...held].sort(([a], [b]) => rowOf(a) - rowOf(b) || a.localeCompare(b)), ([at]) => rowOf(at))];
  const sheet = (inner: string, more = ""): string => `<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="${NS.r}"><sheetData>${inner}</sheetData>${more}</worksheet>`;
  const names = [" ", ...series.map((s) => s.name)].map((n, i) => `<tableColumn id="${i + 1}" name="${n}"/>`).join("");
  const table = `<table xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" id="1" name="Table1" displayName="Table1" ref="A1:${col(series.length)}${categories.length + 1}" totalsRowShown="0"><tableColumns count="${series.length + 1}">${names}</tableColumns></table>`;
  const type = (part: string, kind: string): string => `<Override PartName="${part}" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.${kind}+xml"/>`;
  const edits: readonly (readonly [string, string])[] = [
    ["/xl/worksheets/sheet1.xml", sheet(rows.map(([r, all]) => `<row r="${r}">${all.map(([at, v]) => cell(at, v)).join("")}</row>`).join(""), headed === false ? "" : '<tableParts count="1"><tablePart r:id="rId1"/></tableParts>')],
    ["/xl/worksheets/sheet2.xml", sheet('<row r="1"><c r="A1"><v>7</v></c></row>')],
    ...(headed === false ? [] : ([["/xl/worksheets/_rels/sheet1.xml.rels", relations(related("rId1", "table", "../tables/table1.xml"))], ["/xl/tables/table1.xml", table]] as const)),
    ["/xl/workbook.xml", textOf(doc, "/xl/workbook.xml").replace("</sheets>", '<sheet name="Notes" sheetId="2" r:id="rIdNotes"/></sheets>')],
    ["/xl/styles.xml", textOf(doc, "/xl/styles.xml").replace(/<cellXfs count="\d+">(.*?)<\/cellXfs>/u, '<cellXfs count="2">$1<xf numFmtId="4" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/></cellXfs>')],
  ];
  return saved(doc, [
    ...edits.map(([part, xml]) => ({ part: part as PartName, text: xml })),
    adding(doc, "/xl/_rels/workbook.xml.rels", related("rIdNotes", "worksheet", "worksheets/sheet2.xml")),
    adding(doc, CONTENT_TYPES_PART, type("/xl/worksheets/sheet2.xml", "worksheet") + (headed === false ? "" : type("/xl/tables/table1.xml", "table"))),
  ]);
}

const drawing = (k: number, uri: string): string =>
  `<w:r><w:drawing><wp:inline xmlns:wp="${NS.wp}" xmlns:a="${NS.a}"><wp:extent cx="3810000" cy="2540000"/><wp:docPr id="${k}" name="Chart ${k}" descr="Boats"/><a:graphic><a:graphicData uri="${uri}"><c:chart xmlns:c="${NS.c}" r:id="rIdChart${k}"/></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`;

const BOOK: string = "/word/embeddings/Microsoft_Excel_Worksheet1.xlsx";
export const CHART = "/word/charts/chart1.xml";

/** A Word file of a line, these charts, each in a line of its own and by its figures or its whole part, and a last line. `books`: which workbook each has. */
export function charted(charts: readonly (MadeChart | string)[], books: readonly number[] = charts.map((_, k) => k + 1)): Uint8Array {
  const uri = (c: MadeChart | string): string => (typeof c === "string" ? "http://schemas.microsoft.com/office/drawing/2014/chartex" : NS.c);
  const doc = opened(word(para(run("Boats by season.")) + charts.map((c, k) => para(drawing(k + 1, uri(c)))).join("") + para(run("Under it."))));
  const edits = charts.flatMap((c, k): PartEdit[] => {
    const [part, book] = [CHART.replace("1", String(k + 1)), BOOK.replace("1", String(books[k]))];
    const xml = { part: part as PartName, text: typeof c === "string" ? c : chartXml(c) };
    if (typeof c === "string" || c.book === "none") return [xml];
    const rel = c.book === undefined || c.book === "packed" ? related("rId1", "package", `..${book.slice("/word".length)}`) : related("rId1", "oleObject", "file:///C:/figures.xlsx", ' TargetMode="External"');
    const rels = { part: part.replace("charts/", "charts/_rels/").concat(".rels") as PartName, text: relations(rel) };
    return [xml, rels, ...(rel.includes("External") ? [] : [{ part: book as PartName, bytes: bookOf(c) }])];
  });
  const types = charts.map((c, k) => `<Override PartName="${CHART.replace("1", String(k + 1))}" ContentType="application/vnd.${typeof c === "string" ? "ms-office.chartex" : "openxmlformats-officedocument.drawingml.chart"}+xml"/>`);
  const xlsx = '<Default Extension="xlsx" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"/>';
  // The Office theme, as Word puts one in every file.
  const theme = { part: "/word/theme/theme1.xml" as PartName, text: textOf(opened(xlsxStarter(), "spreadsheet"), "/xl/theme/theme1.xml") };
  const themed = '<Override PartName="/word/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>';
  const relates = charts.map((_, k) => related(`rIdChart${k + 1}`, "chart", `charts/chart${k + 1}.xml`));
  return saved(doc, [
    ...edits,
    theme,
    adding(doc, "/word/_rels/document.xml.rels", relates.join("") + related("rIdTheme", "theme", "theme/theme1.xml")),
    adding(doc, CONTENT_TYPES_PART, xlsx + themed + types.join("")),
  ]);
}

function booked(file: Uint8Array, book: string): OpenDocument {
  const bytes = partBytes(opened(file), book);
  if (bytes?.ok !== true) throw new Error(`no workbook ${book}`);
  return opened(bytes.bytes, "spreadsheet");
}

/** The cells of the workbook's first sheet that hold something, a formula as "=…"; its table's place; and its parts that differ from another file's. */
export function cellsOf(file: Uint8Array, book: string = BOOK): Readonly<Record<string, string | number>> {
  const doc = booked(file, book);
  const strings = [...textOf(doc, "/xl/sharedStrings.xml").matchAll(/<si>.*?<\/si>/gu)].map((m) => m[0].replace(/<[^>]*>/gu, ""));
  const cells = [...textOf(doc, "/xl/worksheets/sheet1.xml").matchAll(/<c r="([A-Z]+\d+)"([^>]*?)(?:\/>|>(.*?)<\/c>)/gu)];
  return Object.fromEntries(
    cells.flatMap(([, at = "", attributes = "", inner = ""]): (readonly [string, string | number])[] => {
      const [formula, value] = [/<f>(.*?)<\/f>/u.exec(inner)?.[1], /<v>(.*?)<\/v>/u.exec(inner)?.[1]];
      if (formula !== undefined) return [[at, `=${formula}`]];
      if (attributes.includes("inlineStr")) return [[at, inner.replace(/<[^>]*>/gu, "")]];
      if (value === undefined) return [];
      return [[at, attributes.includes('t="s"') ? (strings[Number(value)] ?? "") : Number(value)]];
    }),
  );
}
export const bookPart = (file: Uint8Array, part: string, book: string = BOOK): string => textOf(booked(file, book), part);

/** The file with a part written otherwise: its chart's, unless `part` names another. */
export function rewrote(file: Uint8Array, write: (xml: string) => string, part: string = CHART): Uint8Array {
  const doc = opened(file);
  const [was, now] = [textOf(doc, part), write(textOf(doc, part))];
  if (now === was) throw new Error(`nothing of ${part} is written otherwise`);
  return saved(doc, [{ part: part as PartName, text: now }]);
}

/** The parts whose bytes are others in the two files. */
export function partsChanged(was: Uint8Array, now: Uint8Array): string[] {
  const [a, b] = [opened(was), opened(now)];
  const bytes = (doc: OpenDocument, part: string): string => {
    const r = partBytes(doc, part);
    return r?.ok === true ? Buffer.from(r.bytes).toString("latin1") : "";
  };
  return [...new Set([...packageParts(a), ...packageParts(b)].map((p) => p.name))].filter((p) => bytes(a, p) !== bytes(b, p)).sort();
}
