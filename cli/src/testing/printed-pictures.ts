// A Word file and a workbook that hold picture files, each on a line or over cells of its own, and a TIFF in print
// colours (CMYK), for the tests of what programs draw of them.
import { zip } from "../../../engine/service/src/core/opc/packages.fixture.ts";
import { written } from "./files.ts";

const XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';
const REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const DRAWING = "http://schemas.openxmlformats.org/drawingml/2006";
const OFFICE = "application/vnd.openxmlformats-officedocument";

export interface Picture {
  /** Its file's name, which gives its kind. */
  readonly name: string;
  readonly bytes: Uint8Array;
}

const types = (over: readonly (readonly [string, string])[]): string =>
  `${XML}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="jpg" ContentType="image/jpeg"/><Default Extension="tif" ContentType="image/tiff"/><Default Extension="png" ContentType="image/png"/>${over.map(([part, type]) => `<Override PartName="${part}" ContentType="${OFFICE}.${type}+xml"/>`).join("")}</Types>`;

const rels = (list: readonly (readonly [string, string])[]): string =>
  `${XML}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${list.map(([kind, target], k) => `<Relationship Id="rId${k + 1}" Type="${REL}/${kind}" Target="${target}"/>`).join("")}</Relationships>`;

/** Picture `k` of the file, from 1, as an element of `ns`: its name in the file and its image. */
const pic = (ns: string, k: number): string =>
  `<${ns}:nvPicPr><${ns}:cNvPr id="${k}" name="Swatch ${k}" descr="A swatch"/><${ns}:cNvPicPr/></${ns}:nvPicPr><${ns}:blipFill><a:blip r:embed="rId${k}"/><a:stretch><a:fillRect/></a:stretch></${ns}:blipFill><${ns}:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1828800" cy="914400"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></${ns}:spPr>`;

const media = (root: string, pictures: readonly Picture[]): Record<string, Uint8Array> =>
  Object.fromEntries(pictures.map((p) => [`${root}/media/${p.name}`, p.bytes]));

/** A Word file with each picture on a line of its own after one line of words, `size` points wide and high. */
export function pictureWord(name: string, words: string, pictures: readonly Picture[], size: readonly [number, number] = [144, 72]): string {
  const [cx, cy] = [size[0] * 12700, size[1] * 12700];
  const inline = pictures.map(
    (_, i) =>
      `<w:p><w:r><w:drawing><wp:inline><wp:extent cx="${cx}" cy="${cy}"/><wp:docPr id="${i + 1}" name="Swatch ${i + 1}" descr="A swatch"/><a:graphic><a:graphicData uri="${DRAWING}/picture"><pic:pic>${pic("pic", i + 1).replace('cx="1828800" cy="914400"', `cx="${cx}" cy="${cy}"`)}</pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>`,
  );
  return written(
    name,
    zip({
      "[Content_Types].xml": types([["/word/document.xml", "wordprocessingml.document.main"]]),
      "_rels/.rels": rels([["officeDocument", "word/document.xml"]]),
      "word/document.xml": `${XML}<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="${REL}" xmlns:wp="${DRAWING}/wordprocessingDrawing" xmlns:a="${DRAWING}/main" xmlns:pic="${DRAWING}/picture"><w:body><w:p><w:r><w:t>${words}</w:t></w:r></w:p>${inline.join("")}<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="708" w:footer="708" w:gutter="0"/></w:sectPr></w:body></w:document>`,
      "word/_rels/document.xml.rels": rels(pictures.map((p) => ["image", `media/${p.name}`])),
      ...media("word", pictures),
    }),
  );
}

/** A workbook of one sheet, `words` in A1, with each picture over four rows of its own. */
export function pictureBook(name: string, words: string, pictures: readonly Picture[]): string {
  const anchors = pictures.map((_, i) => {
    const at = (col: number, row: number): string =>
      `<xdr:col>${col}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${row}</xdr:row><xdr:rowOff>0</xdr:rowOff>`;
    return `<xdr:twoCellAnchor><xdr:from>${at(1, 4 * i + 2)}</xdr:from><xdr:to>${at(4, 4 * i + 5)}</xdr:to><xdr:pic>${pic("xdr", i + 1)}</xdr:pic><xdr:clientData/></xdr:twoCellAnchor>`;
  });
  const S = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
  return written(
    name,
    zip({
      "[Content_Types].xml": types([
        ["/xl/workbook.xml", "spreadsheetml.sheet.main"],
        ["/xl/worksheets/sheet1.xml", "spreadsheetml.worksheet"],
        ["/xl/drawings/drawing1.xml", "drawing"],
      ]),
      "_rels/.rels": rels([["officeDocument", "xl/workbook.xml"]]),
      "xl/workbook.xml": `${XML}<workbook xmlns="${S}" xmlns:r="${REL}"><sheets><sheet name="Swatches" sheetId="1" r:id="rId1"/></sheets></workbook>`,
      "xl/_rels/workbook.xml.rels": rels([["worksheet", "worksheets/sheet1.xml"]]),
      "xl/worksheets/sheet1.xml": `${XML}<worksheet xmlns="${S}" xmlns:r="${REL}"><sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>${words}</t></is></c></row></sheetData><drawing r:id="rId1"/></worksheet>`,
      "xl/worksheets/_rels/sheet1.xml.rels": rels([["drawing", "../drawings/drawing1.xml"]]),
      "xl/drawings/drawing1.xml": `${XML}<xdr:wsDr xmlns:xdr="${DRAWING}/spreadsheetDrawing" xmlns:a="${DRAWING}/main" xmlns:r="${REL}">${anchors.join("")}</xdr:wsDr>`,
      "xl/drawings/_rels/drawing1.xml.rels": rels(pictures.map((p) => ["image", `../media/${p.name}`])),
      ...media("xl", pictures),
    }),
  );
}

/**
 * A `w` × `h` TIFF of one strip, 8 bits an ink, its every pixel the four `inks`, with `icc` as its profile; the strip
 * plain samples, or as `packed` a JPEG of them.
 */
export function solidTiff(
  w: number,
  h: number,
  inks: readonly [number, number, number, number],
  icc: Uint8Array | null,
  packed: Uint8Array | null = null,
): Uint8Array {
  const samples = packed ?? Uint8Array.from({ length: w * h * 4 }, (_, i) => inks[i % 4] ?? 0);
  const [SHORT, LONG, BYTES] = [3, 4, 7];
  const at = { bits: 8, strip: 16, icc: 16 + samples.length };
  const entries: [number, number, number, number][] = [
    [256, SHORT, 1, w],
    [257, SHORT, 1, h],
    [258, SHORT, 4, at.bits],
    [259, SHORT, 1, packed === null ? 1 : 7],
    [262, SHORT, 1, 5],
    [273, LONG, 1, at.strip],
    [277, SHORT, 1, 4],
    [278, SHORT, 1, h],
    [279, LONG, 1, samples.length],
    ...(icc === null ? [] : [[34675, BYTES, icc.length, at.icc] as [number, number, number, number]]),
  ];
  const first = at.icc + (icc?.length ?? 0) + ((icc?.length ?? 0) % 2);
  const out = new Uint8Array(first + 2 + entries.length * 12 + 4);
  const v = new DataView(out.buffer);
  out.set([0x49, 0x49, 42, 0]);
  v.setUint32(4, first, true);
  for (let k = 0; k < 4; k++) v.setUint16(at.bits + 2 * k, 8, true);
  out.set(samples, at.strip);
  if (icc !== null) out.set(icc, at.icc);
  v.setUint16(first, entries.length, true);
  entries.forEach(([tag, type, count, value], k) => {
    const e = first + 2 + k * 12;
    v.setUint16(e, tag, true);
    v.setUint16(e + 2, type, true);
    v.setUint32(e + 4, count, true);
    if (type === SHORT && count === 1) v.setUint16(e + 8, value, true);
    else v.setUint32(e + 8, value, true);
  });
  return out;
}
