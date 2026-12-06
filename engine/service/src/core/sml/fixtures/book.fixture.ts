// Workbooks for core/sml's tests, written part by part: sheets with their relationships, the workbook's names and
// properties, styles, shared strings, and any further part with its content type. Strict writes Strict namespaces.
import type { OpenDocument } from "@agentic-office/contracts";
import { strToU8, zipSync } from "fflate";
import { DEFAULT_LIMITS, openPackage } from "../../opc/index.ts";
import type { WorkbookModel } from "../model.ts";
import { readWorkbook } from "../read.ts";

const DECL = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n';
const PKG = "http://schemas.openxmlformats.org/package/2006/relationships";
const T_R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const S_R = "http://purl.oclc.org/ooxml/officeDocument/relationships";
const T_S = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const S_S = "http://purl.oclc.org/ooxml/spreadsheetml/main";
const CT = "application/vnd.openxmlformats-officedocument.spreadsheetml";

export interface RelSpec {
  readonly id: string;
  /** The last segment of an officeDocument relationship type, or a whole type URI. */
  readonly type: string;
  readonly target: string;
  readonly external?: boolean;
}
export interface SheetSpec {
  readonly name: string;
  /** The children of <worksheet>, or of <chartsheet>. */
  readonly body: string;
  readonly state?: "hidden" | "veryHidden";
  readonly kind?: "worksheet" | "chartsheet";
  readonly rels?: readonly RelSpec[];
  readonly sheetId?: number;
}
export interface PartSpec {
  readonly contentType: string;
  readonly text: string | Uint8Array;
  readonly rels?: readonly RelSpec[];
}
export interface BookSpec {
  readonly sheets: readonly SheetSpec[];
  /** The children of <definedNames>. */
  readonly names?: string;
  /** Attributes of <workbookPr>, and of <calcPr>. */
  readonly workbookPr?: string;
  readonly calcPr?: string;
  /** The children of <styleSheet>. */
  readonly styles?: string;
  /** Plain texts, or the children of <sst>. */
  readonly strings?: readonly string[] | string;
  /** Further parts by their path in the archive. */
  readonly parts?: Readonly<Record<string, PartSpec>>;
  readonly bookRels?: readonly RelSpec[];
  readonly strict?: boolean;
  /** Further <sheet> elements, written as they are: one whose r:id names no relationship. */
  readonly unplaced?: string;
  /** The namespace of every SpreadsheetML part, in place of the transitional or Strict one. */
  readonly namespace?: string;
}

const esc = (s: string): string =>
  s.replace(/&/gu, "&amp;").replace(/</gu, "&lt;").replace(/"/gu, "&quot;");

function relsXml(rels: readonly RelSpec[], strict: boolean): string {
  const base = strict ? S_R : T_R;
  const items = rels
    .map((r) => {
      const type = r.type.includes("/") ? r.type : `${base}/${r.type}`;
      const mode = r.external === true ? ' TargetMode="External"' : "";
      return `<Relationship Id="${r.id}" Type="${type}" Target="${esc(r.target)}"${mode}/>`;
    })
    .join("");
  return `${DECL}<Relationships xmlns="${PKG}">${items}</Relationships>`;
}

function relsPath(path: string): string {
  const slash = path.lastIndexOf("/");
  return `${path.slice(0, slash + 1)}_rels/${path.slice(slash + 1)}.rels`;
}

export function bookFiles(spec: BookSpec): Record<string, string | Uint8Array> {
  const strict = spec.strict === true;
  const ns = spec.namespace ?? (strict ? S_S : T_S);
  const r = strict ? S_R : T_R;
  const files: Record<string, string | Uint8Array> = {};
  const overrides: string[] = [
    `<Override PartName="/xl/workbook.xml" ContentType="${CT}.sheet.main+xml"/>`,
  ];
  const bookRels: RelSpec[] = [...(spec.bookRels ?? [])];
  spec.sheets.forEach((s, k) => {
    const kind = s.kind ?? "worksheet";
    const path = `xl/${kind}s/sheet${k + 1}.xml`;
    files[path] = `${DECL}<${kind} xmlns="${ns}" xmlns:r="${r}">${s.body}</${kind}>`;
    overrides.push(`<Override PartName="/${path}" ContentType="${CT}.${kind}+xml"/>`);
    bookRels.push({ id: `rIdS${k + 1}`, type: kind, target: `${kind}s/sheet${k + 1}.xml` });
    if (s.rels !== undefined) files[relsPath(path)] = relsXml(s.rels, strict);
  });
  const sheets = spec.sheets
    .map((s, k) => {
      const state = s.state === undefined ? "" : ` state="${s.state}"`;
      return `<sheet name="${esc(s.name)}" sheetId="${s.sheetId ?? k + 1}"${state} r:id="rIdS${k + 1}"/>`;
    })
    .join("");
  const names = spec.names === undefined ? "" : `<definedNames>${spec.names}</definedNames>`;
  const pr = spec.workbookPr === undefined ? "" : `<workbookPr ${spec.workbookPr}/>`;
  const calc = spec.calcPr === undefined ? "" : `<calcPr ${spec.calcPr}/>`;
  files["xl/workbook.xml"] =
    `${DECL}<workbook xmlns="${ns}" xmlns:r="${r}">${pr}<sheets>${sheets}${spec.unplaced ?? ""}</sheets>${names}${calc}</workbook>`;
  if (spec.styles !== undefined) {
    files["xl/styles.xml"] = `${DECL}<styleSheet xmlns="${ns}">${spec.styles}</styleSheet>`;
    overrides.push(`<Override PartName="/xl/styles.xml" ContentType="${CT}.styles+xml"/>`);
    bookRels.push({ id: "rIdStyles", type: "styles", target: "styles.xml" });
  }
  if (spec.strings !== undefined) {
    const body =
      typeof spec.strings === "string"
        ? spec.strings
        : spec.strings.map((s) => `<si><t xml:space="preserve">${esc(s)}</t></si>`).join("");
    files["xl/sharedStrings.xml"] = `${DECL}<sst xmlns="${ns}">${body}</sst>`;
    overrides.push(
      `<Override PartName="/xl/sharedStrings.xml" ContentType="${CT}.sharedStrings+xml"/>`,
    );
    bookRels.push({ id: "rIdStrings", type: "sharedStrings", target: "sharedStrings.xml" });
  }
  for (const [path, p] of Object.entries(spec.parts ?? {})) {
    files[path] = p.text;
    overrides.push(`<Override PartName="/${path}" ContentType="${p.contentType}"/>`);
    if (p.rels !== undefined) files[relsPath(path)] = relsXml(p.rels, strict);
  }
  files["xl/_rels/workbook.xml.rels"] = relsXml(bookRels, strict);
  files["_rels/.rels"] = relsXml(
    [{ id: "rId1", type: "officeDocument", target: "xl/workbook.xml" }],
    strict,
  );
  files["[Content_Types].xml"] =
    `${DECL}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="vml" ContentType="application/vnd.openxmlformats-officedocument.vmlDrawing"/><Default Extension="bin" ContentType="application/vnd.ms-office.vbaProject"/>${overrides.join("")}</Types>`;
  return files;
}

export function bookBytes(spec: BookSpec): Uint8Array {
  const entries: Record<string, Uint8Array> = {};
  for (const [name, value] of Object.entries(bookFiles(spec)))
    entries[name] = typeof value === "string" ? strToU8(value) : value;
  return zipSync(entries, { level: 6, mtime: new Date(2020, 0, 1) });
}

export function openBook(spec: BookSpec): OpenDocument {
  const r = openPackage(bookBytes(spec), DEFAULT_LIMITS, ["spreadsheet"]);
  if (!r.ok) throw new Error(`${r.refusal.reason}: ${r.refusal.detail}`);
  return r.doc;
}

export function model(spec: BookSpec): WorkbookModel {
  const r = readWorkbook(openBook(spec));
  if (!r.ok) throw new Error(`${r.refusal.reason}: ${r.refusal.detail}`);
  return r.model;
}

/** A row of cells: [ref, inner XML of <c>, attributes]. */
export function row(
  r: number,
  cells: readonly (readonly [string, string, string?])[],
  attrs = "",
): string {
  const cs = cells
    .map(([ref, inner, a]) => `<c r="${ref}"${a === undefined ? "" : ` ${a}`}>${inner}</c>`)
    .join("");
  return `<row r="${r}"${attrs === "" ? "" : ` ${attrs}`}>${cs}</row>`;
}

export function sheetData(...rows: readonly string[]): string {
  return `<sheetData>${rows.join("")}</sheetData>`;
}
