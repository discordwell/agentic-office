// The package of a generated workbook: parts in a fixed order, relationships numbered in that order, fixed archive
// dates and compression (reference/ooxml.ts writePackage), so the same book always gives the same bytes.
import { encodeXml, writePackage } from "../../reference/ooxml.ts";
import { escAttr, escText } from "../../reference/xml.ts";
import type { XBook, XSheet } from "./book.ts";
import { BASE, stylesXml } from "./styles.ts";
import { Looks } from "./looks.ts";
import {
  appXml,
  chartXml,
  commentsXml,
  coreXml,
  drawingPartXml,
  metadataXml,
  noteCell,
  sharedStringsXml,
  tableXml,
  vmlXml,
} from "./write-parts.ts";
import { MAIN, REL, sheetXml, Strings, type SheetRels } from "./write-sheet.ts";

export const DECL = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n';
const PKG_REL = "http://schemas.openxmlformats.org/package/2006/relationships";
const CT = "application/vnd.openxmlformats-officedocument";

type Rel = readonly [id: string, type: string, target: string, external?: boolean];

function relsXml(list: readonly Rel[]): string {
  const items = list.map(([id, type, target, external]) => {
    const full = type.startsWith("http") ? type : `${REL}/${type}`;
    const mode = external === true ? ' TargetMode="External"' : "";
    return `<Relationship Id="${id}" Type="${full}" Target="${escAttr(target)}"${mode}/>`;
  });
  return `${DECL}<Relationships xmlns="${PKG_REL}">${items.join("")}</Relationships>`;
}

const hasSpill = (book: XBook): boolean =>
  book.sheets.some((s) =>
    [...s.cells.values()].some((line) =>
      [...line.values()].some((c) => c.store?.kind === "array" && c.store.dynamic),
    ),
  );

interface Numbering {
  table: number;
  comments: number;
  drawing: number;
  image: number;
}
/** A part's text, or a picture's bytes. */
type PartData = string | Uint8Array;

/** A sheet's own parts and its rels part, numbering tables, comments and drawings across the book. */
function sheetParts(
  sheet: XSheet,
  i: number,
  n: Numbering,
  out: Map<string, PartData>,
  types: string[],
): SheetRels {
  const rels: Rel[] = [];
  const hyperlinks = new Map<number, string>();
  sheet.hyperlinks.forEach((h, k) => {
    if (h.target === undefined) return;
    const id = `rId${rels.length + 1}`;
    rels.push([id, "hyperlink", h.target, true]);
    hyperlinks.set(k, id);
  });
  let drawing: string | null = null;
  if (sheet.chart !== null || sheet.pictures.length > 0) {
    const d = ++n.drawing;
    drawing = `rId${rels.length + 1}`;
    rels.push([drawing, "drawing", `../drawings/drawing${d}.xml`]);
    // A book with a chart alone keeps one part order: the drawing, its rels, the chart.
    const drawingRels: Rel[] =
      sheet.chart === null ? [] : [["rId1", "chart", `../charts/chart${d}.xml`]];
    const media = sheet.pictures.map((p): [string, Uint8Array] => {
      const k = ++n.image;
      drawingRels.push([`rId${drawingRels.length + 1}`, "image", `../media/image${k}.png`]);
      return [`xl/media/image${k}.png`, p.png];
    });
    out.set(`xl/drawings/drawing${d}.xml`, drawingPartXml(DECL, sheet.chart, sheet.pictures));
    out.set(`xl/drawings/_rels/drawing${d}.xml.rels`, relsXml(drawingRels));
    if (sheet.chart !== null) out.set(`xl/charts/chart${d}.xml`, chartXml(DECL, sheet.chart));
    for (const [name, png] of media) out.set(name, png);
    types.push(`/xl/drawings/drawing${d}.xml|${CT}.drawing+xml`);
    if (sheet.chart !== null) types.push(`/xl/charts/chart${d}.xml|${CT}.drawingml.chart+xml`);
  }
  let legacyDrawing: string | null = null;
  if (sheet.notes.length > 0) {
    const k = ++n.comments;
    legacyDrawing = `rId${rels.length + 1}`;
    rels.push([legacyDrawing, "vmlDrawing", `../drawings/vmlDrawing${k}.vml`]);
    rels.push([`rId${rels.length + 1}`, "comments", `../comments${k}.xml`]);
    out.set(`xl/comments${k}.xml`, commentsXml(DECL, sheet.notes));
    out.set(`xl/drawings/vmlDrawing${k}.vml`, vmlXml(sheet.notes, i, noteCell));
    types.push(`/xl/comments${k}.xml|${CT}.spreadsheetml.comments+xml`);
  }
  const tables = sheet.tables.map((t) => {
    const k = ++n.table;
    const id = `rId${rels.length + 1}`;
    rels.push([id, "table", `../tables/table${k}.xml`]);
    out.set(`xl/tables/table${k}.xml`, tableXml(DECL, k, t));
    types.push(`/xl/tables/table${k}.xml|${CT}.spreadsheetml.table+xml`);
    return id;
  });
  if (rels.length > 0) out.set(`xl/worksheets/_rels/sheet${i + 1}.xml.rels`, relsXml(rels));
  return { hyperlinks, drawing, legacyDrawing, tables };
}

function workbookXml(book: XBook): string {
  const active = Math.max(
    0,
    book.sheets.findIndex((s) => s.state === "visible"),
  );
  const sheets = book.sheets.map((s, i) => {
    const state = s.state === "visible" ? "" : ` state="${s.state}"`;
    return `<sheet name="${escAttr(s.name)}" sheetId="${i + 1}"${state} r:id="rId${i + 1}"/>`;
  });
  const names = [...book.names]
    .sort((a, b) => a.name.toUpperCase().localeCompare(b.name.toUpperCase()))
    .map((d) => {
      const local = d.local === undefined ? "" : ` localSheetId="${d.local}"`;
      const hidden = d.hidden === true ? ' hidden="1"' : "";
      return `<definedName name="${escAttr(d.name)}"${local}${hidden}>${escText(d.formula)}</definedName>`;
    });
  const pr = book.date1904 ? '<workbookPr date1904="1"/>' : "<workbookPr/>";
  const defined = names.length === 0 ? "" : `<definedNames>${names.join("")}</definedNames>`;
  return `${DECL}<workbook xmlns="${MAIN}" xmlns:r="${REL}">${pr}<bookViews><workbookView activeTab="${active}"/></bookViews><sheets>${sheets.join("")}</sheets>${defined}<calcPr calcId="191029"/></workbook>`;
}

/** The parts of a book, by name, in the order the archive holds them. */
export function bookParts(book: XBook): Map<string, PartData> {
  const strings = new Strings();
  const looks = new Looks(BASE);
  const n: Numbering = { table: 0, comments: 0, drawing: 0, image: 0 };
  const own = new Map<string, PartData>();
  const types: string[] = [];
  const active = Math.max(
    0,
    book.sheets.findIndex((s) => s.state === "visible"),
  );
  const sheets = book.sheets.map((s, i) =>
    sheetXml(s, strings, sheetParts(s, i, n, own, types), DECL, i === active, looks),
  );
  const spill = hasSpill(book);
  const count = book.sheets.length;
  const wbRels: Rel[] = [
    ...book.sheets.map((_, i): Rel => [`rId${i + 1}`, "worksheet", `worksheets/sheet${i + 1}.xml`]),
    [`rId${count + 1}`, "styles", "styles.xml"],
    [`rId${count + 2}`, "sharedStrings", "sharedStrings.xml"],
    ...(spill ? [[`rId${count + 3}`, "sheetMetadata", "metadata.xml"] as Rel] : []),
  ];
  const overrides = [
    `/xl/workbook.xml|${CT}.spreadsheetml.sheet.main+xml`,
    ...book.sheets.map(
      (_, i) => `/xl/worksheets/sheet${i + 1}.xml|${CT}.spreadsheetml.worksheet+xml`,
    ),
    `/xl/styles.xml|${CT}.spreadsheetml.styles+xml`,
    `/xl/sharedStrings.xml|${CT}.spreadsheetml.sharedStrings+xml`,
    ...types,
    ...(spill ? [`/xl/metadata.xml|${CT}.spreadsheetml.sheetMetadata+xml`] : []),
    "/docProps/core.xml|application/vnd.openxmlformats-package.core-properties+xml",
    `/docProps/app.xml|${CT}.extended-properties+xml`,
  ].map((o) => {
    const [part, type] = o.split("|");
    return `<Override PartName="${part}" ContentType="${type}"/>`;
  });
  const vml = n.comments > 0 ? `<Default Extension="vml" ContentType="${CT}.vmlDrawing"/>` : "";
  const png = n.image > 0 ? '<Default Extension="png" ContentType="image/png"/>' : "";
  const out = new Map<string, PartData>([
    [
      "[Content_Types].xml",
      `${DECL}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>${png}${vml}${overrides.join("")}</Types>`,
    ],
    [
      "_rels/.rels",
      relsXml([
        ["rId1", "officeDocument", "xl/workbook.xml"],
        ["rId2", `${PKG_REL}/metadata/core-properties`, "docProps/core.xml"],
        ["rId3", "extended-properties", "docProps/app.xml"],
      ]),
    ],
    ["xl/workbook.xml", workbookXml(book)],
    ["xl/_rels/workbook.xml.rels", relsXml(wbRels)],
    ...sheets.map((x, i): [string, string] => [`xl/worksheets/sheet${i + 1}.xml`, x]),
    ["xl/styles.xml", stylesXml(DECL, MAIN, looks)],
    ["xl/sharedStrings.xml", sharedStringsXml(DECL, strings.uses, strings.items)],
    ...own,
  ]);
  if (spill) out.set("xl/metadata.xml", metadataXml(DECL));
  out.set("docProps/core.xml", coreXml(DECL, book.title));
  out.set(
    "docProps/app.xml",
    appXml(
      DECL,
      book.sheets.map((s) => s.name),
    ),
  );
  return out;
}

export function writeXlsx(book: XBook): Uint8Array {
  const parts = bookParts(book);
  const names = [...parts.keys()];
  return writePackage(
    names,
    new Map(
      names.map((k) => {
        const data = parts.get(k) ?? "";
        return [k, typeof data === "string" ? encodeXml(data) : data];
      }),
    ),
  );
}
