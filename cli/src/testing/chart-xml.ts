// The first chart part of a deck or a workbook, read and rewritten: a chart as PowerPoint or Excel writes it, with the
// number formats and data labels the generators do not write.
import { readFileSync } from "node:fs";
import type { OpenDocument } from "@agentic-office/contracts";
import type { PartName } from "@agentic-office/types";
import {
  DEFAULT_LIMITS,
  openPackage,
  packageParts,
  partBytes,
  partXml,
  replaceParts,
  savePackage,
} from "@agentic-office/service/core";

function opened(bytes: Uint8Array): OpenDocument {
  const o = openPackage(bytes, DEFAULT_LIMITS, ["presentation", "spreadsheet"]);
  if (!o.ok) throw new Error(`the file does not open: ${o.refusal.reason}`);
  return o.doc;
}

/** The first chart part's name and text. */
function firstChart(doc: OpenDocument): { readonly part: PartName; readonly xml: string } {
  const names = packageParts(doc).map((p) => p.name);
  const part = names.filter((n) => /^\/(?:ppt|xl)\/charts\/chart\d+\.xml$/u.test(n)).sort()[0];
  const x = part === undefined ? undefined : partXml(doc, part);
  if (part === undefined || x === undefined || !x.ok) throw new Error("the file has no chart part");
  return { part, xml: x.xml.text };
}

export const chartXmlOf = (file: string): string =>
  firstChart(opened(new Uint8Array(readFileSync(file)))).xml;

/** The stored points of each chart that draws cells of the sheet: its categories, then its values. */
export function storedPoints(file: string, sheet: string): string[][] {
  const doc = opened(new Uint8Array(readFileSync(file)));
  const texts = packageParts(doc)
    .filter((p) => /^\/xl\/charts\/chart\d+\.xml$/u.test(p.name))
    .flatMap((p) => {
      const x = partXml(doc, p.name);
      return x?.ok === true && x.xml.text.includes(`<c:f>${sheet}!`) ? [x.xml.text] : [];
    });
  return texts.flatMap((t) =>
    [...t.matchAll(/<c:(?:cat|val)>.*?<\/c:(?:cat|val)>/gsu)].map(([k]) => [...k.matchAll(/<c:v>([^<]*)<\/c:v>/gu)].map((v) => v[1] ?? "")),
  );
}

/** The file with its first chart part through `edit`, which must change it. */
export const withChartXml = (bytes: Uint8Array, edit: (xml: string) => string): Uint8Array =>
  withPart(bytes, firstChart(opened(bytes)).part, edit);

/** The file with one XML part of it through `edit`, which must change it. */
export function withPart(bytes: Uint8Array, name: string, edit: (xml: string) => string): Uint8Array {
  const doc = opened(bytes);
  const part = name as PartName;
  const read = partXml(doc, part);
  if (read?.ok !== true) throw new Error(`the file has no XML part ${name}`);
  const xml = read.xml.text;
  const text = edit(xml);
  if (text === xml) throw new Error(`${part} was left as it was`);
  const r = replaceParts(doc, [{ part, text }]);
  if (!r.ok) throw new Error(`${part} was not replaced: ${r.refusal.reason}`);
  return savePackage(r.doc);
}

/** The file with the first sheet of its one chart's data workbook through `edit`, which must change it. */
export function withChartSheet(bytes: Uint8Array, edit: (xml: string) => string): Uint8Array {
  const doc = opened(bytes);
  const part = packageParts(doc).find((p) => /\/embeddings\/[^/]+\.xlsx$/u.test(p.name))?.name;
  const book = part === undefined ? undefined : partBytes(doc, part);
  if (part === undefined || book?.ok !== true) throw new Error("the file has no data workbook");
  const r = replaceParts(doc, [{ part, bytes: withPart(book.bytes, "/xl/worksheets/sheet1.xml", edit) }]);
  if (!r.ok) throw new Error(`${part} was not replaced: ${r.refusal.reason}`);
  return savePackage(r.doc);
}

/** Each c:dLbls's c:numFmt in the chart's text, as `code|sourceLinked`; "none" for one with no c:numFmt. */
export const labelFormats = (xml: string): string[] =>
  [...xml.matchAll(/<c:dLbls>.*?<\/c:dLbls>/gsu)].map((m) => {
    const f = /<c:numFmt formatCode="([^"]*)" sourceLinked="(\d)"\/>/u.exec(m[0]);
    return f === null ? "none" : `${f[1] ?? ""}|${f[2] ?? ""}`;
  });

/** The value axis's c:numFmt, as `code|sourceLinked`; "none" with none. */
export const axisFormat = (xml: string): string => {
  const axis = /<c:valAx>.*?<\/c:valAx>/su.exec(xml)?.[0] ?? "";
  const f = /<c:numFmt formatCode="([^"]*)" sourceLinked="(\d)"\/>/u.exec(axis);
  return f === null ? "none" : `${f[1] ?? ""}|${f[2] ?? ""}`;
};

/** Each value cache's c:formatCode, in order. */
export const cacheFormats = (xml: string): string[] =>
  [...xml.matchAll(/<c:numCache><c:formatCode>([^<]*)<\/c:formatCode>/gu)].map((m) => m[1] ?? "");
