// Entries are stored, in a fixed order with the earliest DOS date, so the same table gives the same bytes. `node
// fy27-stormwater.build.ts --write` writes the file; fy27-stormwater.test.ts holds it equal to buildFy27().
import { writeFileSync } from "node:fs";
import { fileURLToPath } from "node:url";
import { crc32 } from "@agentic-office/service/core";
import {
  chart,
  COMMENTS,
  CONTENT_TYPES,
  DRAWING,
  DRAWING_RELS,
  LINES_RELS,
  RATES_RELS,
  ROOT_RELS,
  sharedStrings,
  STYLES,
  VML,
  WORKBOOK,
  WORKBOOK_RELS,
} from "./fy27-stormwater.parts.ts";
import { FUNDS, linesSheet, ratesSheet, Strings, type Totals } from "./fy27-stormwater.sheets.ts";

export const FY27_FILE = "FY27 stormwater budget.xlsx";

/** The parts in the order the archive holds them. */
export function fy27Parts(): {
  readonly parts: ReadonlyMap<string, string>;
  readonly totals: Totals;
} {
  const sst = new Strings();
  const lines = linesSheet(sst);
  const rates = ratesSheet(sst);
  const parts = new Map<string, string>([
    ["[Content_Types].xml", CONTENT_TYPES],
    ["_rels/.rels", ROOT_RELS],
    ["xl/workbook.xml", WORKBOOK],
    ["xl/_rels/workbook.xml.rels", WORKBOOK_RELS],
    ["xl/styles.xml", STYLES],
    ["xl/sharedStrings.xml", sharedStrings(sst)],
    ["xl/worksheets/sheet1.xml", lines.xml],
    ["xl/worksheets/sheet2.xml", rates],
    ["xl/worksheets/_rels/sheet1.xml.rels", LINES_RELS],
    ["xl/worksheets/_rels/sheet2.xml.rels", RATES_RELS],
    ["xl/comments1.xml", COMMENTS],
    ["xl/drawings/vmlDrawing1.vml", VML],
    ["xl/drawings/drawing1.xml", DRAWING],
    ["xl/drawings/_rels/drawing1.xml.rels", DRAWING_RELS],
    ["xl/charts/chart1.xml", chart(FUNDS)],
  ]);
  return { parts, totals: lines.totals };
}

const u16 = (n: number): number[] => [n & 0xff, (n >>> 8) & 0xff];
const u32 = (n: number): number[] => [
  n & 0xff,
  (n >>> 8) & 0xff,
  (n >>> 16) & 0xff,
  (n >>> 24) & 0xff,
];
/** 1980-01-01 00:00. */
const DOS = [...u16(0), ...u16(0x0021)];

/** A ZIP archive of stored entries: local records, then the central directory, then the end record. */
export function storedZip(entries: ReadonlyMap<string, Uint8Array>): Uint8Array {
  const chunks: Uint8Array[] = [];
  const central: number[] = [];
  let offset = 0;
  for (const [name, data] of entries) {
    const path = new TextEncoder().encode(name);
    const crc = crc32(data) >>> 0;
    const common = [
      ...u16(20),
      ...u16(0),
      ...u16(0),
      ...DOS,
      ...u32(crc),
      ...u32(data.length),
      ...u32(data.length),
      ...u16(path.length),
      ...u16(0),
    ];
    const local = Uint8Array.from([...u32(0x04034b50), ...common, ...path]);
    chunks.push(local, data);
    central.push(
      ...u32(0x02014b50),
      ...u16(20),
      ...common,
      ...u16(0),
      ...u16(0),
      ...u16(0),
      ...u32(0),
      ...u32(offset),
      ...path,
    );
    offset += local.length + data.length;
  }
  const end = [
    ...u32(0x06054b50),
    ...u16(0),
    ...u16(0),
    ...u16(entries.size),
    ...u16(entries.size),
    ...u32(central.length),
    ...u32(offset),
    ...u16(0),
  ];
  chunks.push(Uint8Array.from(central), Uint8Array.from(end));
  const out = new Uint8Array(chunks.reduce((n, c) => n + c.length, 0));
  let at = 0;
  for (const c of chunks) {
    out.set(c, at);
    at += c.length;
  }
  return out;
}

export function buildFy27(): Uint8Array {
  const encoder = new TextEncoder();
  const { parts } = fy27Parts();
  return storedZip(new Map([...parts].map(([name, xml]) => [name, encoder.encode(xml)])));
}

if (process.argv[1] === fileURLToPath(import.meta.url) && process.argv.includes("--write"))
  writeFileSync(new URL("./fy27-stormwater.xlsx", import.meta.url), buildFy27());
