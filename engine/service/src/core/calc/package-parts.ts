// The workbook-level parts of the calculation package: content types, the root and workbook relationships, the
// workbook part with its sheets, names, date system and calcPr, the styles cut to number formats and cellXfs, the
// shared strings as texts only, and each table with its range, columns and row counts.
import type { TableModel, WorkbookModel } from "../sml/index.ts";
import { escapeAttribute, escapeText } from "../xml/index.ts";
import { spaceAttr, xstring } from "./cells.ts";
import type { FilledRows } from "./filled-rows.ts";
import { inCells } from "./named-tables.ts";
import type { PlainColumns } from "./plain-columns.ts";

const MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const PKG_REL = "http://schemas.openxmlformats.org/package/2006/relationships";
const CT = "application/vnd.openxmlformats-officedocument.spreadsheetml";
const DECL = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';

export interface Layout {
  /** The sheets in tab order, each at xl/worksheets/sheet{n}.xml. */
  readonly sheets: number;
  /** The table parts, each at xl/tables/table{n}.xml. */
  readonly tables: number;
  readonly metadata: boolean;
}

export function contentTypes(l: Layout): string {
  const over = (part: string, type: string): string =>
    `<Override PartName="${part}" ContentType="${type}"/>`;
  const parts = [
    over("/xl/workbook.xml", `${CT}.sheet.main+xml`),
    over("/xl/styles.xml", `${CT}.styles+xml`),
    over("/xl/sharedStrings.xml", `${CT}.sharedStrings+xml`),
  ];
  for (let i = 1; i <= l.sheets; i++)
    parts.push(over(`/xl/worksheets/sheet${i}.xml`, `${CT}.worksheet+xml`));
  for (let i = 1; i <= l.tables; i++)
    parts.push(over(`/xl/tables/table${i}.xml`, `${CT}.table+xml`));
  if (l.metadata) parts.push(over("/xl/metadata.xml", `${CT}.sheetMetadata+xml`));
  return `${DECL}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>${parts.join("")}</Types>`;
}

function relationships(list: readonly (readonly [string, string])[]): string {
  const rels = list.map(
    ([type, target], i) => `<Relationship Id="rId${i + 1}" Type="${type}" Target="${target}"/>`,
  );
  return `${DECL}<Relationships xmlns="${PKG_REL}">${rels.join("")}</Relationships>`;
}

export const ROOT_RELS: string = relationships([[`${REL}/officeDocument`, "xl/workbook.xml"]]);

export function workbookRels(l: Layout): string {
  const list: [string, string][] = [];
  for (let i = 1; i <= l.sheets; i++) list.push([`${REL}/worksheet`, `worksheets/sheet${i}.xml`]);
  list.push([`${REL}/styles`, "styles.xml"], [`${REL}/sharedStrings`, "sharedStrings.xml"]);
  if (l.metadata) list.push([`${REL}/sheetMetadata`, "metadata.xml"]);
  return relationships(list);
}

export function tableRels(first: number, count: number): string {
  const list: [string, string][] = [];
  for (let i = 0; i < count; i++) list.push([`${REL}/table`, `../tables/table${first + i}.xml`]);
  return relationships(list);
}

/**
 * Every sheet in tab order, sheet n at rId{n}, each a worksheet whatever its kind, so a formula that names a chart
 * sheet still finds a sheet of that name; then each sheet of `more`. date1904 sits on workbookPr: calcPr has no such
 * attribute.
 */
export function workbookXml(
  model: WorkbookModel,
  rows: FilledRows,
  more: readonly { readonly name: string; readonly key: number }[] = [],
): string {
  const sheets = [...model.sheets, ...more].map(
    (s, i) =>
      `<sheet name="${escapeAttribute(s.name)}" sheetId="${String(s.key)}" r:id="rId${i + 1}"/>`,
  );
  const index = new Map(model.sheets.map((s, i) => [s.key, i] as const));
  const names = model.names.flatMap((n) => {
    const local = n.scope === null ? null : index.get(n.scope);
    if (local === undefined) return [];
    const scope = local === null ? "" : ` localSheetId="${local}"`;
    const hidden = n.hidden ? ' hidden="1"' : "";
    return [
      `<definedName name="${escapeAttribute(n.name)}"${scope}${hidden}>${escapeText(rows.formula(inCells(model, n.formula), null))}</definedName>`,
    ];
  });
  const pr = model.date1904 ? '<workbookPr date1904="1"/>' : "<workbookPr/>";
  const defined = names.length === 0 ? "" : `<definedNames>${names.join("")}</definedNames>`;
  const calc = model.calc.iterate ? '<calcPr iterate="1"/>' : "<calcPr/>";
  return `${DECL}<workbook xmlns="${MAIN}" xmlns:r="${REL}">${pr}<sheets>${sheets.join("")}</sheets>${defined}${calc}</workbook>`;
}

/** Number formats and cellXfs at their indexes; one font, fill and border that every xf names. */
export function stylesXml(model: WorkbookModel): string {
  const own = [...model.styles.numFmts].map(
    ([id, code]) => `<numFmt numFmtId="${id}" formatCode="${escapeAttribute(code)}"/>`,
  );
  const ids: number[] = [];
  for (const xf of model.styles.xfs) ids[Number(xf.index)] = xf.numFmtId;
  const xfs = Array.from(
    { length: Math.max(ids.length, 1) },
    (_, i) =>
      `<xf numFmtId="${ids[i] ?? 0}" fontId="0" fillId="0" borderId="0" xfId="0"${(ids[i] ?? 0) === 0 ? "" : ' applyNumberFormat="1"'}/>`,
  );
  const numFmts =
    own.length === 0 ? "" : `<numFmts count="${own.length}">${own.join("")}</numFmts>`;
  return (
    `${DECL}<styleSheet xmlns="${MAIN}">${numFmts}` +
    '<fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>' +
    '<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>' +
    '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>' +
    '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>' +
    `<cellXfs count="${xfs.length}">${xfs.join("")}</cellXfs>` +
    '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>' +
    "</styleSheet>"
  );
}

/** The package's shared strings: each distinct text once, by first use. */
export class StringTable {
  readonly #index = new Map<string, number>();
  readonly #texts: string[] = [];

  indexOf(s: string): number {
    let i = this.#index.get(s);
    if (i === undefined) {
      i = this.#texts.length;
      this.#index.set(s, i);
      this.#texts.push(s);
    }
    return i;
  }

  xml(): string {
    const items = this.#texts.map((s) => `<si><t${spaceAttr(s)}>${xstring(s)}</t></si>`);
    return `${DECL}<sst xmlns="${MAIN}" count="${items.length}" uniqueCount="${items.length}">${items.join("")}</sst>`;
  }
}

/** A table as structured references read it. IronCalc keys a table by its name attribute, so both carry the name. */
export function tableXml(t: TableModel, id: number, ref: string, named: PlainColumns): string {
  const name = escapeAttribute(t.name);
  const names = named.of(t);
  const columns = t.columns.map((c, i) => `<tableColumn id="${c.id}" name="${escapeAttribute(names[i] ?? c.name)}"/>`);
  return (
    `${DECL}<table xmlns="${MAIN}" id="${id}" name="${name}" displayName="${name}" ref="${ref}"` +
    ` headerRowCount="${t.header ? 1 : 0}" totalsRowCount="${t.totals ? 1 : 0}">` +
    `<tableColumns count="${columns.length}">${columns.join("")}</tableColumns></table>`
  );
}
