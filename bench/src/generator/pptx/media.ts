// The kept units the generator writes: PNG pictures (ISO/IEC 15948: IHDR, one IDAT, IEND, each with its CRC-32), a
// clustered column chart part with its caches (ECMA-376 Part 1), and the chart's embedded workbook, a small
// SpreadsheetML package that holds the chart's numbers, as PowerPoint embeds one.
import { zlibSync } from "fflate";
import { encodeXml, writePackage } from "../../reference/ooxml.ts";
import { escText } from "../../reference/xml.ts";
import { DECL, NS_A, NS_R } from "./masters.ts";
import type { GChart, GMedia } from "./model.ts";

const CRC_TABLE = Array.from({ length: 256 }, (_, n) => {
  let c = n;
  for (let k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
  return c >>> 0;
});
function crc32(bytes: Uint8Array): number {
  let c = 0xffffffff;
  for (const b of bytes) c = (CRC_TABLE[(c ^ b) & 0xff] ?? 0) ^ (c >>> 8);
  return (c ^ 0xffffffff) >>> 0;
}

function chunk(type: string, data: Uint8Array): Uint8Array {
  const out = new Uint8Array(12 + data.length);
  const view = new DataView(out.buffer);
  view.setUint32(0, data.length);
  out.set(new TextEncoder().encode(type), 4);
  out.set(data, 8);
  view.setUint32(8 + data.length, crc32(out.subarray(4, 8 + data.length)));
  return out;
}

export function pngOf(m: GMedia): Uint8Array {
  const header = new Uint8Array(13);
  const hv = new DataView(header.buffer);
  hv.setUint32(0, m.w);
  hv.setUint32(4, m.h);
  header.set([8, 2, 0, 0, 0], 8);
  const row = new Uint8Array(1 + m.w * 3);
  for (let x = 0; x < m.w; x++) {
    const hex = m.bands[Math.floor((x * m.bands.length) / m.w)] ?? "808080";
    row.set(
      [0, 2, 4].map((i) => parseInt(hex.slice(i, i + 2), 16)),
      1 + x * 3,
    );
  }
  const raw = new Uint8Array(row.length * m.h);
  for (let y = 0; y < m.h; y++) raw.set(row, y * row.length);
  if (m.disc !== undefined) {
    const rgb = [0, 2, 4].map((i) => parseInt(m.disc?.slice(i, i + 2) ?? "80", 16));
    const r = Math.min(m.w, m.h) * 0.3;
    for (let y = 0; y < m.h; y++)
      for (let x = 0; x < m.w; x++)
        if ((x + 0.5 - m.w / 2) ** 2 + (y + 0.5 - m.h / 2) ** 2 <= r * r)
          raw.set(rgb, y * row.length + 1 + x * 3);
  }
  const parts = [
    new Uint8Array([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]),
    chunk("IHDR", header),
    chunk("IDAT", zlibSync(raw, { level: 6 })),
    chunk("IEND", new Uint8Array()),
  ];
  const out = new Uint8Array(parts.reduce((n, p) => n + p.length, 0));
  let at = 0;
  for (const p of parts) {
    out.set(p, at);
    at += p.length;
  }
  return out;
}

const col = (i: number): string => String.fromCharCode(66 + i);
const pts = (values: readonly (string | number)[]): string =>
  values.map((v, i) => `<c:pt idx="${i}"><c:v>${escText(String(v))}</c:v></c:pt>`).join("");

export function chartXml(c: GChart): string {
  const last = c.categories.length + 1;
  const series = c.series
    .map(
      (s, i) =>
        `<c:ser><c:idx val="${i}"/><c:order val="${i}"/><c:tx><c:strRef><c:f>Sheet1!$${col(i)}$1</c:f>` +
        `<c:strCache><c:ptCount val="1"/>${pts([s.name])}</c:strCache></c:strRef></c:tx><c:invertIfNegative val="0"/>` +
        `<c:cat><c:strRef><c:f>Sheet1!$A$2:$A$${last}</c:f><c:strCache><c:ptCount val="${c.categories.length}"/>` +
        `${pts(c.categories)}</c:strCache></c:strRef></c:cat><c:val><c:numRef><c:f>Sheet1!$${col(i)}$2:$${col(i)}$${last}</c:f>` +
        `<c:numCache><c:formatCode>General</c:formatCode><c:ptCount val="${s.values.length}"/>${pts(s.values)}</c:numCache></c:numRef></c:val></c:ser>`,
    )
    .join("");
  const axis = (kind: "catAx" | "valAx", id: number, cross: number, pos: string): string =>
    `<c:${kind}><c:axId val="${id}"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/>` +
    `<c:axPos val="${pos}"/><c:crossAx val="${cross}"/></c:${kind}>`;
  return (
    `${DECL}<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="${NS_A}" xmlns:r="${NS_R}">` +
    '<c:date1904 val="0"/><c:roundedCorners val="0"/><c:chart><c:title><c:tx><c:rich><a:bodyPr/><a:lstStyle/>' +
    `<a:p><a:r><a:rPr lang="en-US"/><a:t>${escText(c.title)}</a:t></a:r></a:p></c:rich></c:tx><c:overlay val="0"/></c:title>` +
    '<c:autoTitleDeleted val="0"/><c:plotArea><c:layout/><c:barChart><c:barDir val="col"/><c:grouping val="clustered"/>' +
    `<c:varyColors val="0"/>${series}<c:gapWidth val="150"/><c:axId val="501"/><c:axId val="502"/></c:barChart>` +
    `${axis("catAx", 501, 502, "b")}${axis("valAx", 502, 501, "l")}</c:plotArea>` +
    '<c:legend><c:legendPos val="b"/><c:overlay val="0"/></c:legend><c:plotVisOnly val="1"/></c:chart>' +
    '<c:externalData r:id="rId1"><c:autoUpdate val="0"/></c:externalData></c:chartSpace>'
  );
}

const SML = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const ODR = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

/** The chart's numbers as a workbook: categories down column A, one series per column after it. */
export function chartWorkbook(c: GChart): Uint8Array {
  const cell = (ref: string, v: string | number): string =>
    typeof v === "number"
      ? `<c r="${ref}"><v>${v}</v></c>`
      : `<c r="${ref}" t="inlineStr"><is><t>${escText(v)}</t></is></c>`;
  const head = `<row r="1">${cell("A1", "")}${c.series.map((s, i) => cell(`${col(i)}1`, s.name)).join("")}</row>`;
  const body = c.categories
    .map(
      (cat, r) =>
        `<row r="${r + 2}">${cell(`A${r + 2}`, cat)}${c.series.map((s, i) => cell(`${col(i)}${r + 2}`, s.values[r] ?? 0)).join("")}</row>`,
    )
    .join("");
  const parts = new Map<string, string>([
    [
      "[Content_Types].xml",
      `${DECL}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">` +
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
        '<Default Extension="xml" ContentType="application/xml"/>' +
        '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>' +
        '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>',
    ],
    [
      "_rels/.rels",
      `${DECL}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` +
        `<Relationship Id="rId1" Type="${ODR}/officeDocument" Target="xl/workbook.xml"/></Relationships>`,
    ],
    [
      "xl/workbook.xml",
      `${DECL}<workbook xmlns="${SML}" xmlns:r="${ODR}"><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>`,
    ],
    [
      "xl/_rels/workbook.xml.rels",
      `${DECL}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` +
        `<Relationship Id="rId1" Type="${ODR}/worksheet" Target="worksheets/sheet1.xml"/></Relationships>`,
    ],
    [
      "xl/worksheets/sheet1.xml",
      `${DECL}<worksheet xmlns="${SML}"><sheetData>${head}${body}</sheetData></worksheet>`,
    ],
  ]);
  return writePackage([...parts.keys()], new Map([...parts].map(([k, v]) => [k, encodeXml(v)])));
}
