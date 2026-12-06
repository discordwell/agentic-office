// The calculation package: a transitional package written from the model, never the person's file, holding what
// recalculation needs and nothing else. IronCalc's own loader hangs on conditional formats and refuses Strict files,
// so neither reaches it. The engine never sees this package's bytes again: values go back into the person's
// file through the patch writer.
import type { CalcPackage, OpenDocument } from "@agentic-office/contracts";
import { columnLetters, formatA1, type RangeAt } from "@agentic-office/types";
import { strToU8, zipSync } from "fflate";
import { mainDocumentPart, partBytes, relationshipsOf, transitionalType } from "../opc/index.ts";
import type { CellModel, SheetModel, WorkbookModel } from "../sml/index.ts";
import { escapeText } from "../xml/index.ts";
import { spaceAttr, valueXml } from "./cells.ts";
import {
  contentTypes,
  ROOT_RELS,
  StringTable,
  stylesXml,
  tableRels,
  tableXml,
  workbookRels,
  workbookXml,
} from "./package-parts.ts";
import { engineText } from "./text-round.ts";

/** Whether the package gives this cell its formula. Data tables, pivots and members are written as their values. */
export function engineFormula(c: CellModel): boolean {
  const f = c.formula;
  return f !== null && f.storage !== "data_table" && f.stored !== "";
}

const area = (r: RangeAt): string => formatA1(r, null);

function formulaCell(c: CellModel, ref: string, attrs: string): string {
  const f = c.formula;
  if (f === null) return "";
  const v = c.cached === null ? null : valueXml(c.cached);
  const t = v?.t === null || v === null ? "" : ` t="${v.t}"`;
  // IronCalc marks a spill by cm="1" alone and reads no metadata.xml, whatever index the file's own cm names.
  const cm = f.storage === "dynamic_array" ? ' cm="1"' : "";
  const array =
    (f.storage === "array" || f.storage === "dynamic_array") && f.spill !== null
      ? ` t="array" ref="${area(f.spill)}"`
      : "";
  const value = v === null ? "" : `<v>${v.v}</v>`;
  const text = array === "" ? engineText(f.stored) : f.stored;
  return `<c r="${ref}"${attrs}${t}${cm}><f${array}>${escapeText(text)}</f>${value}</c>`;
}

function valueCell(c: CellModel, ref: string, attrs: string, strings: StringTable): string {
  const v = c.cached;
  if (v === null) return "";
  // IronCalc reads a member's t="s" as a cell of its own, which blocks the spill: a member's text is t="str".
  const member = c.role === "spill_member" || c.role === "array_member";
  if (v.kind === "text" && !member)
    return `<c r="${ref}"${attrs} t="s"><v>${strings.indexOf(v.s)}</v></c>`;
  const x = valueXml(v);
  const space = v.kind === "text" ? spaceAttr(v.s) : "";
  return `<c r="${ref}"${attrs}${x.t === null ? "" : ` t="${x.t}"`}><v${space}>${x.v}</v></c>`;
}

function sheetXml(s: SheetModel, strings: StringTable, xfs: number, tables: number): string {
  const rows: string[] = [];
  for (const r of s.cells.rowNumbers()) {
    const cells: string[] = [];
    for (const c of s.cells.row(r)) {
      const ref = `${columnLetters(c.at.col)}${c.at.row}`;
      // An xf the file does not hold reads as 0, as Excel reads it (sml StyleTable.xf).
      const xf = Number(c.xf);
      const attrs = xf === 0 || xf >= xfs ? "" : ` s="${xf}"`;
      const xml = engineFormula(c) ? formulaCell(c, ref, attrs) : valueCell(c, ref, attrs, strings);
      if (xml !== "") cells.push(xml);
    }
    if (cells.length > 0) rows.push(`<row r="${r}">${cells.join("")}</row>`);
  }
  const parts = Array.from({ length: tables }, (_, i) => `<tablePart r:id="rId${i + 1}"/>`);
  const tableParts =
    tables === 0 ? "" : `<tableParts count="${tables}">${parts.join("")}</tableParts>`;
  return (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" ' +
    'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
    `<sheetData>${rows.join("")}</sheetData>${tableParts}</worksheet>`
  );
}

/** The file's xl/metadata.xml, copied byte for byte: the cm indexes of dynamic arrays point into it. */
function metadataOf(doc: OpenDocument): Uint8Array | null {
  const rel = relationshipsOf(doc, mainDocumentPart(doc)).find(
    (r) => r.part !== null && transitionalType(r.type).endsWith("/sheetMetadata"),
  );
  if (rel?.part == null) return null;
  const b = partBytes(doc, rel.part);
  return b?.ok === true ? b.bytes : null;
}

export function writeCalcPackage(doc: OpenDocument, model: WorkbookModel): CalcPackage {
  const strings = new StringTable();
  const files: Record<string, Uint8Array> = {};
  let table = 0;
  let formulaCells = 0;
  const xfs = model.styles.xfs.reduce((n, x) => Math.max(n, Number(x.index) + 1), 1);
  model.sheets.forEach((s, i) => {
    const n = i + 1;
    const own = s.kind === "worksheet" || s.kind === "macrosheet" ? s.tables : [];
    files[`xl/worksheets/sheet${n}.xml`] = strToU8(sheetXml(s, strings, xfs, own.length));
    if (own.length > 0)
      files[`xl/worksheets/_rels/sheet${n}.xml.rels`] = strToU8(tableRels(table + 1, own.length));
    for (const t of own) {
      table++;
      files[`xl/tables/table${table}.xml`] = strToU8(tableXml(t, table, area(t.range)));
    }
    for (const r of s.cells.rowNumbers())
      for (const c of s.cells.row(r)) if (engineFormula(c)) formulaCells++;
  });
  const metadata = metadataOf(doc);
  const layout = { sheets: model.sheets.length, tables: table, metadata: metadata !== null };
  files["[Content_Types].xml"] = strToU8(contentTypes(layout));
  files["_rels/.rels"] = strToU8(ROOT_RELS);
  files["xl/workbook.xml"] = strToU8(workbookXml(model));
  files["xl/_rels/workbook.xml.rels"] = strToU8(workbookRels(layout));
  files["xl/styles.xml"] = strToU8(stylesXml(model));
  files["xl/sharedStrings.xml"] = strToU8(strings.xml());
  if (metadata !== null) files["xl/metadata.xml"] = metadata;
  return {
    // Stored, not deflated: the engine reads it once, in the same process's memory.
    bytes: zipSync(files, { level: 0 }),
    sheets: model.sheets.map((s) => ({ key: s.key, name: s.name })),
    formulaCells,
  };
}
