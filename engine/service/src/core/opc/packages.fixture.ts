// Packages for the package layer's tests: a small workbook, an archive whose local records lie in another order
// than its central directory, and OLE2 compound files.
import { strToU8, zipSync } from "fflate";

const DECL = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n';
const R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const STRICT_R = "http://purl.oclc.org/ooxml/officeDocument/relationships";
const S = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
export const SHEET_MAIN =
  "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml";
const WORKSHEET = "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml";

export interface WorkbookOptions {
  readonly mainType?: string;
  readonly strict?: boolean;
  readonly sheets?: number;
  /** Replaces the text of xl/worksheets/sheet1.xml. */
  readonly sheet1?: string;
}

export function sheetXml(rows: number): string {
  const cells = Array.from(
    { length: rows },
    (_, k) => `<row r="${k + 1}"><c r="A${k + 1}"><v>${k}</v></c></row>`,
  ).join("");
  return `${DECL}<worksheet xmlns="${S}"><sheetData>${cells}</sheetData></worksheet>`;
}

export function workbookFiles(o: WorkbookOptions = {}): Record<string, string> {
  const n = o.sheets ?? 2;
  const r = o.strict === true ? STRICT_R : R;
  const ns = o.strict === true ? "http://purl.oclc.org/ooxml/spreadsheetml/main" : S;
  const ids = Array.from({ length: n }, (_, k) => k + 1);
  const files: Record<string, string> = {
    "[Content_Types].xml": `${DECL}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="${o.mainType ?? SHEET_MAIN}"/>${ids.map((k) => `<Override PartName="/xl/worksheets/sheet${k}.xml" ContentType="${WORKSHEET}"/>`).join("")}</Types>`,
    "_rels/.rels": `${DECL}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${r}/officeDocument" Target="xl/workbook.xml"/></Relationships>`,
    "xl/workbook.xml": `${DECL}<workbook xmlns="${ns}" xmlns:r="${r}"><sheets>${ids.map((k) => `<sheet name="S${k}" sheetId="${k}" r:id="rId${k}"/>`).join("")}</sheets></workbook>`,
    "xl/_rels/workbook.xml.rels": `${DECL}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${ids.map((k) => `<Relationship Id="rId${k}" Type="${r}/worksheet" Target="worksheets/sheet${k}.xml"/>`).join("")}</Relationships>`,
  };
  for (const k of ids) files[`xl/worksheets/sheet${k}.xml`] = sheetXml(50 * k);
  if (o.sheet1 !== undefined) files["xl/worksheets/sheet1.xml"] = o.sheet1;
  return files;
}

export function zip(files: Record<string, string | Uint8Array>): Uint8Array {
  const entries: Record<string, Uint8Array> = {};
  for (const [name, value] of Object.entries(files))
    entries[name] = typeof value === "string" ? strToU8(value) : value;
  return zipSync(entries, { level: 6, mtime: new Date(2020, 0, 1) });
}

export function workbook(o: WorkbookOptions = {}): Uint8Array {
  return zip(workbookFiles(o));
}

/** The same archive with its local records in reverse order and its central directory as it was. */
export function reversedRecords(archive: Uint8Array): Uint8Array {
  const v = new DataView(archive.buffer, archive.byteOffset, archive.byteLength);
  const end = archive.length - 22;
  const count = v.getUint16(end + 10, true);
  const cdAt = v.getUint32(end + 16, true);
  const centrals: Uint8Array[] = [];
  const locals: Uint8Array[] = [];
  for (let k = 0, p = cdAt; k < count; k++) {
    const length =
      46 + v.getUint16(p + 28, true) + v.getUint16(p + 30, true) + v.getUint16(p + 32, true);
    const at = v.getUint32(p + 42, true);
    const size =
      30 + v.getUint16(at + 26, true) + v.getUint16(at + 28, true) + v.getUint32(p + 20, true);
    centrals.push(archive.slice(p, p + length));
    locals.push(archive.subarray(at, at + size));
    p += length;
  }
  const out = new Uint8Array(archive.length);
  let at = 0;
  for (let k = count - 1; k >= 0; k--) {
    new DataView(centrals[k]!.buffer).setUint32(42, at, true);
    out.set(locals[k]!, at);
    at += locals[k]!.length;
  }
  for (const c of centrals) {
    out.set(c, at);
    at += c.length;
  }
  out.set(archive.subarray(end), at);
  return out;
}

/** A compound file of 512-byte sectors: FAT in sector 0, the directory in sector 1, a root entry and streams. */
export function compoundFile(streams: readonly string[]): Uint8Array {
  const out = new Uint8Array(512 * 3);
  const v = new DataView(out.buffer);
  out.set([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1]);
  v.setUint16(0x18, 0x3e, true);
  v.setUint16(0x1a, 3, true);
  v.setUint16(0x1c, 0xfffe, true);
  v.setUint16(0x1e, 9, true);
  v.setUint16(0x20, 6, true);
  v.setUint32(0x2c, 1, true);
  v.setUint32(0x30, 1, true);
  v.setUint32(0x44, 0xfffffffe, true);
  for (let i = 0; i < 109; i++) v.setUint32(0x4c + 4 * i, i === 0 ? 0 : 0xffffffff, true);
  for (let i = 0; i < 128; i++) v.setUint32(512 + 4 * i, 0xffffffff, true);
  v.setUint32(512, 0xfffffffd, true);
  v.setUint32(516, 0xfffffffe, true);
  ["Root Entry", ...streams].slice(0, 4).forEach((name, k) => {
    const e = 1024 + 128 * k;
    for (let i = 0; i < name.length; i++) v.setUint16(e + 2 * i, name.charCodeAt(i), true);
    v.setUint16(e + 0x40, 2 * name.length + 2, true);
    v.setUint8(e + 0x42, k === 0 ? 5 : 2);
  });
  return out;
}

/** Each entry's local record as it lies in the archive, in the order of the directory. */
export function recordsOf(zip: Uint8Array): { readonly name: string; readonly at: number; readonly bytes: string }[] {
  const v = new DataView(zip.buffer, zip.byteOffset, zip.byteLength);
  let p = v.getUint32(zip.length - 6, true);
  return Array.from({ length: v.getUint16(zip.length - 12, true) }, () => {
    const [name, at] = [v.getUint16(p + 28, true), v.getUint32(p + 42, true)];
    const length = 30 + v.getUint16(at + 26, true) + v.getUint16(at + 28, true) + v.getUint32(p + 20, true);
    const record = { name: String.fromCharCode(...zip.subarray(p + 46, p + 46 + name)), at, bytes: zip.subarray(at, at + length).join() };
    p += 46 + name + v.getUint16(p + 30, true) + v.getUint16(p + 32, true);
    return record;
  });
}
