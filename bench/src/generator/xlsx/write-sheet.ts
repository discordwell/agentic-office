// One worksheet part, in the element order of ECMA-376 Part 1, 18.3.1.99 (CT_Worksheet). Every part is written as
// reference/xml.ts serialises, so its parse and print of an unedited part gives the same bytes.
import { escAttr, escText } from "../../reference/xml.ts";
import { cellName } from "./a1.ts";
import type { ErrorValue, Run, Scalar, XCell, XRule, XSheet, XValidation } from "./book.ts";
import type { Looks } from "./looks.ts";
import { DXF_INDEX, styleIndex } from "./styles.ts";

export const MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
export const REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const X14 = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main";
const XM = "http://schemas.microsoft.com/office/excel/2006/main";
const X14_CF = "{78C0D931-6437-407d-A8EE-F0AAD7539E65}";
const X14_DV = "{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}";
const X14_SPARK = "{05C60535-1F16-4fd2-B633-F4F36F0B64E0}";

/** Shared strings in order of first use. */
export class Strings {
  readonly #index = new Map<string, number>();
  readonly items: string[] = [];
  uses = 0;

  of(key: string, xml: string): number {
    this.uses++;
    const at = this.#index.get(key);
    if (at !== undefined) return at;
    this.#index.set(key, this.items.length);
    this.items.push(xml);
    return this.items.length - 1;
  }
}

const t = (text: string): string =>
  text !== text.trim() || text.includes("\n")
    ? `<t xml:space="preserve">${escText(text)}</t>`
    : `<t>${escText(text)}</t>`;

function runsXml(runs: readonly Run[]): string {
  return runs
    .map((r) => {
      const props = `${r.bold === true ? "<b/>" : ""}${r.italic === true ? "<i/>" : ""}`;
      return `<r><rPr>${props}<sz val="11"/><color theme="1"/><rFont val="Calibri"/><family val="2"/><scheme val="minor"/></rPr>${t(r.text)}</r>`;
    })
    .join("");
}

const isError = (v: Scalar | ErrorValue): v is ErrorValue => typeof v === "object";

/** The `t` of a cell that stores this value: "" for a number. */
function typeOf(v: Scalar | ErrorValue | undefined, formula: boolean): string {
  if (v === undefined || typeof v === "number") return "";
  if (typeof v === "boolean") return "b";
  if (isError(v)) return "e";
  return formula ? "str" : "s";
}

function valueText(v: Scalar | ErrorValue): string {
  if (typeof v === "boolean") return v ? "1" : "0";
  if (isError(v)) return v.error;
  return typeof v === "number" ? String(v) : v;
}

function formulaXml(c: XCell): string {
  const s = c.store;
  const f = c.f ?? "";
  if (s === undefined) return `<f>${escText(f)}</f>`;
  if (s.kind === "shared")
    return s.ref === null
      ? `<f t="shared" si="${s.si}"/>`
      : `<f t="shared" ref="${s.ref}" si="${s.si}">${escText(f)}</f>`;
  if (s.kind === "array") return `<f t="array" ref="${s.ref}">${escText(f)}</f>`;
  const r2 = s.r2 === null ? "" : ` r2="${s.r2}"`;
  return `<f t="dataTable" ref="${s.ref}" dt2D="${s.dt2D ? 1 : 0}" dtr="${s.dtr ? 1 : 0}" r1="${s.r1}"${r2}/>`;
}

function cellXml(ref: string, c: XCell, strings: Strings, looks: Looks): string {
  const index =
    c.s === undefined || c.s === "normal"
      ? 0
      : typeof c.s === "string"
        ? styleIndex(c.s)
        : looks.xf(c.s);
  const s = index === 0 ? "" : ` s="${index}"`;
  const formula = c.f !== undefined || (c.store !== undefined && c.member !== true);
  const result = formula || c.member === true;
  const cm = c.store?.kind === "array" && c.store.dynamic && c.member !== true ? ' cm="1"' : "";
  if (c.runs !== undefined) {
    const at = strings.of(`r:${JSON.stringify(c.runs)}`, `<si>${runsXml(c.runs)}</si>`);
    return `<c r="${ref}"${s} t="s"><v>${at}</v></c>`;
  }
  if (!result && typeof c.v === "string") {
    if (c.inline === true) return `<c r="${ref}"${s} t="inlineStr"><is>${t(c.v)}</is></c>`;
    const at = strings.of(`t:${c.v}`, `<si>${t(c.v)}</si>`);
    return `<c r="${ref}"${s} t="s"><v>${at}</v></c>`;
  }
  const type = typeOf(c.v, result);
  const tAttr = type === "" ? "" : ` t="${type}"`;
  const f = formula ? formulaXml(c) : "";
  const v = c.v === undefined ? "" : `<v>${escText(valueText(c.v))}</v>`;
  const body = `${f}${v}`;
  return body === ""
    ? `<c r="${ref}"${s}${tAttr}${cm}/>`
    : `<c r="${ref}"${s}${tAttr}${cm}>${body}</c>`;
}

function viewsXml(sheet: XSheet, selected: boolean): string {
  const tab = selected ? ' tabSelected="1"' : "";
  const fr = sheet.freeze;
  if (fr === null) return `<sheetViews><sheetView${tab} workbookViewId="0"/></sheetViews>`;
  const split = `${fr.cols > 0 ? ` xSplit="${fr.cols}"` : ""}${fr.rows > 0 ? ` ySplit="${fr.rows}"` : ""}`;
  const pane = fr.cols > 0 && fr.rows > 0 ? "bottomRight" : fr.rows > 0 ? "bottomLeft" : "topRight";
  const tl = cellName(fr.rows + 1, fr.cols + 1);
  return `<sheetViews><sheetView${tab} workbookViewId="0"><pane${split} topLeftCell="${tl}" activePane="${pane}" state="frozen"/><selection pane="${pane}" activeCell="${tl}" sqref="${tl}"/></sheetView></sheetViews>`;
}

function rulesXml(rules: readonly XRule[], looks: Looks): string {
  return rules
    .map(
      (r, i) =>
        `<conditionalFormatting sqref="${r.sqref}"><cfRule type="expression" dxfId="${typeof r.dxf === "string" ? DXF_INDEX[r.dxf] : looks.dxf(r.dxf)}" priority="${i + 1}"><formula>${escText(r.formula)}</formula></cfRule></conditionalFormatting>`,
    )
    .join("");
}

function validationAttrs(v: XValidation): string {
  const op = v.type === "list" ? "" : ' operator="between"';
  return `type="${v.type}"${op} allowBlank="1" showInputMessage="1" showErrorMessage="1"`;
}

function validationsXml(list: readonly XValidation[]): string {
  if (list.length === 0) return "";
  const items = list.map((v) => {
    const f2 = v.formula2 === undefined ? "" : `<formula2>${escText(v.formula2)}</formula2>`;
    return `<dataValidation ${validationAttrs(v)} sqref="${v.sqref}"><formula1>${escText(v.formula1)}</formula1>${f2}</dataValidation>`;
  });
  return `<dataValidations count="${list.length}">${items.join("")}</dataValidations>`;
}

/** The x14 blocks of extLst: conditional formats and validation that name another sheet, as Excel 2010 writes them. */
function extXml(sheet: XSheet, firstPriority: number): string {
  const exts: string[] = [];
  if (sheet.x14Conditional.length > 0) {
    const items = sheet.x14Conditional.map((r, i) => {
      const id = `{00000000-0000-4000-8000-${String(i + 1).padStart(12, "0")}}`;
      return `<x14:conditionalFormatting xmlns:xm="${XM}"><x14:cfRule type="expression" priority="${firstPriority + i}" id="${id}"><xm:f>${escText(r.formula)}</xm:f><x14:dxf><font><b/></font></x14:dxf></x14:cfRule><xm:sqref>${r.sqref}</xm:sqref></x14:conditionalFormatting>`;
    });
    exts.push(
      `<ext uri="${X14_CF}" xmlns:x14="${X14}"><x14:conditionalFormattings>${items.join("")}</x14:conditionalFormattings></ext>`,
    );
  }
  if (sheet.x14Validations.length > 0) {
    const items = sheet.x14Validations.map(
      (v) =>
        `<x14:dataValidation ${validationAttrs(v)}><x14:formula1><xm:f>${escText(v.formula1)}</xm:f></x14:formula1><xm:sqref>${v.sqref}</xm:sqref></x14:dataValidation>`,
    );
    exts.push(
      `<ext uri="${X14_DV}" xmlns:x14="${X14}"><x14:dataValidations count="${items.length}" xmlns:xm="${XM}">${items.join("")}</x14:dataValidations></ext>`,
    );
  }
  if (sheet.sparklines.length > 0) {
    const groups = sheet.sparklines.map((g) => {
      const c = (tag: string, hex: string): string => `<x14:${tag} rgb="FF${hex}"/>`;
      const colours = `${c("colorSeries", g.color)}${c("colorNegative", "D00000")}${c("colorAxis", "000000")}${c("colorMarkers", "D00000")}${c("colorFirst", "D00000")}${c("colorLast", "D00000")}${c("colorHigh", "D00000")}${c("colorLow", "D00000")}`;
      const lines = g.lines.map(
        (l) =>
          `<x14:sparkline><xm:f>${escText(l.data)}</xm:f><xm:sqref>${l.ref}</xm:sqref></x14:sparkline>`,
      );
      return `<x14:sparklineGroup displayEmptyCellsAs="gap">${colours}<x14:sparklines>${lines.join("")}</x14:sparklines></x14:sparklineGroup>`;
    });
    exts.push(
      `<ext uri="${X14_SPARK}" xmlns:x14="${X14}"><x14:sparklineGroups xmlns:xm="${XM}">${groups.join("")}</x14:sparklineGroups></ext>`,
    );
  }
  return exts.length === 0 ? "" : `<extLst>${exts.join("")}</extLst>`;
}

/** Relationship ids of the parts a sheet names, in the order its rels part lists them. */
export interface SheetRels {
  readonly hyperlinks: ReadonlyMap<number, string>;
  readonly drawing: string | null;
  readonly legacyDrawing: string | null;
  readonly tables: readonly string[];
}

function hyperlinksXml(sheet: XSheet, rels: SheetRels): string {
  if (sheet.hyperlinks.length === 0) return "";
  const items = sheet.hyperlinks.map((h, i) => {
    const target = rels.hyperlinks.get(i);
    const where =
      target === undefined ? ` location="${escAttr(h.location ?? "")}"` : ` r:id="${target}"`;
    return `<hyperlink ref="${h.ref}"${where} display="${escAttr(h.display)}"/>`;
  });
  return `<hyperlinks>${items.join("")}</hyperlinks>`;
}

function letters(s: string): number {
  let n = 0;
  for (let i = 0; i < s.length; i++) n = n * 26 + s.charCodeAt(i) - 64;
  return n;
}

/**
 * The cells of each table's header row, as "row,col". They are written with no style of their own: Excel draws a
 * table style's font and fill only where a cell has none of its own, so a pale header fill under the Normal font
 * shows the style's white font on pale blue.
 */
function headerCells(sheet: XSheet): Set<string> {
  const out = new Set<string>();
  for (const t of sheet.tables) {
    const m = /^([A-Z]+)(\d+):([A-Z]+)\d+$/u.exec(t.ref);
    if (m === null) continue;
    for (let c = letters(m[1] ?? ""); c <= letters(m[3] ?? ""); c++) out.add(`${m[2] ?? ""},${c}`);
  }
  return out;
}

function sheetDataXml(sheet: XSheet, strings: Strings, looks: Looks): string {
  const headers = headerCells(sheet);
  const rows = sheet.rows().map(([r, cells]) => {
    const hidden = sheet.hiddenRows.has(r) ? ' hidden="1"' : "";
    const body = cells
      .map(([c, cell]) =>
        cellXml(
          cellName(r, c),
          headers.has(`${r},${c}`) ? { ...cell, s: "normal" } : cell,
          strings,
          looks,
        ),
      )
      .join("");
    return `<row r="${r}"${hidden}>${body}</row>`;
  });
  return rows.length === 0 ? "<sheetData/>" : `<sheetData>${rows.join("")}</sheetData>`;
}

export function sheetXml(
  sheet: XSheet,
  strings: Strings,
  rels: SheetRels,
  decl: string,
  selected: boolean,
  looks: Looks,
): string {
  const dim = sheet.dimension() ?? "A1";
  const cols =
    sheet.cols.length === 0
      ? ""
      : `<cols>${sheet.cols.map((c) => `<col min="${c.min}" max="${c.max}" width="${c.width}"${c.hidden === true ? ' hidden="1"' : ""} customWidth="1"/>`).join("")}</cols>`;
  const merges =
    sheet.merges.length === 0
      ? ""
      : `<mergeCells count="${sheet.merges.length}">${sheet.merges.map((m) => `<mergeCell ref="${m}"/>`).join("")}</mergeCells>`;
  return [
    `${decl}<worksheet xmlns="${MAIN}" xmlns:r="${REL}">`,
    `<dimension ref="${dim}"/>`,
    viewsXml(sheet, selected),
    '<sheetFormatPr defaultRowHeight="15"/>',
    cols,
    sheetDataXml(sheet, strings, looks),
    sheet.autoFilter === null ? "" : `<autoFilter ref="${sheet.autoFilter}"/>`,
    merges,
    rulesXml(sheet.conditional, looks),
    validationsXml(sheet.validations),
    hyperlinksXml(sheet, rels),
    '<pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/>',
    rels.drawing === null ? "" : `<drawing r:id="${rels.drawing}"/>`,
    rels.legacyDrawing === null ? "" : `<legacyDrawing r:id="${rels.legacyDrawing}"/>`,
    rels.tables.length === 0
      ? ""
      : `<tableParts count="${rels.tables.length}">${rels.tables.map((id) => `<tablePart r:id="${id}"/>`).join("")}</tableParts>`,
    extXml(sheet, sheet.conditional.length + 1),
    "</worksheet>",
  ].join("");
}
