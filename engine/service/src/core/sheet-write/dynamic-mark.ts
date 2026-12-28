// The mark of a formula whose answer fills as many cells as it needs: a cell's cm, which names an entry of
// xl/metadata.xml ([MS-XLSX] 2.6.80 dynamicArrayProperties). A program takes a formula without it for one entered over
// just its own cells. The workbook's own entry is taken where it has one; else one is added, and the part with it.
import type { OpenDocument } from "@agentic-office/contracts";
import type { PartName } from "@agentic-office/types";
import { mainDocumentPart, partXml, registryEdits, relationshipsOf, XML_DECLARATION, type PartEdit } from "../opc/index.ts";
import { relOfType } from "../sml/book-parts.ts";
import { dynamicTest } from "../sml/metadata.ts";
import { childElements, localName, spliceXml, tagName, type XmlSplice, type XmlTokens } from "../xml/index.ts";

const MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const XDA = "http://schemas.microsoft.com/office/spreadsheetml/2017/dynamicarray";
const REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/sheetMetadata";
const TYPE = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheetMetadata+xml";

const endTagStart = (t: XmlTokens, el: number): number => t.start[t.pair[el] ?? el] ?? 0;
const KIND = 'name="XLDAPR" minSupportedVersion="120000" copy="1" pasteAll="1" pasteValues="1" merge="1" splitFirst="1" rowColShift="1" clearFormats="1" clearComments="1" assign="1" coerce="1" cellMeta="1"';
const future = (p: string): string =>
  `<${p}futureMetadata name="XLDAPR" count="1"><${p}bk><${p}extLst><${p}ext uri="{bdbb8cdc-fa1e-496e-a857-3c3f30c029c3}"><xda:dynamicArrayProperties xmlns:xda="${XDA}" fDynamic="1" fCollapsed="0"/></${p}ext></${p}extLst></${p}bk></${p}futureMetadata>`;

/** The number that marks a cell so, and the edits that make it stand for that; none where the workbook has one. */
export function dynamicMark(doc: OpenDocument): { readonly cm: number; readonly edits: readonly PartEdit[] } {
  const book = mainDocumentPart(doc);
  const part = relOfType(relationshipsOf(doc, book), "sheetMetadata")?.part;
  const read = part == null ? undefined : partXml(doc, part);
  if (part == null || read?.ok !== true) {
    const name = "/xl/metadata.xml" as PartName;
    const text = `${XML_DECLARATION}<metadata xmlns="${MAIN}"><metadataTypes count="1"><metadataType ${KIND}/></metadataTypes>${future("")}<cellMetadata count="1"><bk><rc t="1" v="0"/></bk></cellMetadata></metadata>`;
    return { cm: 1, edits: [{ part: name, text }, ...registryEdits(doc, [{ source: book, fresh: [{ name, rel: REL, type: TYPE }] }]).edits] };
  }
  const t = read.xml.tokens;
  const all = childElements(t, t.root);
  const named = (local: string): number | undefined => all.find((k) => localName(tagName(t, k)) === local);
  const [types, cells] = [named("metadataTypes"), named("cellMetadata")];
  const marks = cells === undefined ? 0 : childElements(t, cells).length;
  const isDynamic = dynamicTest(t);
  for (let cm = 1; cm <= marks; cm++) if (isDynamic(cm)) return { cm, edits: [] };
  return { cm: marks + 1, edits: [{ part, text: spliceXml(t.source, added(t, all, types, cells)) }] };
}

/** What gives a metadata part without such an entry one, each list with its count, in the order the format has them. */
function added(t: XmlTokens, all: readonly number[], types: number | undefined, cells: number | undefined): XmlSplice[] {
  const p = tagName(t, t.root).slice(0, -"metadata".length);
  const kind = (types === undefined ? 0 : childElements(t, types).length) + 1;
  const at = (k: number | undefined): number => (k === undefined ? endTagStart(t, t.root) : (t.start[k] ?? 0));
  const after = (...locals: string[]): number => at(all.find((k) => locals.includes(localName(tagName(t, k)))));
  const into = (list: number, text: string): XmlSplice[] => {
    const start = t.start[list] ?? 0;
    const head = t.source.slice(start, t.source.indexOf(">", start) + 1);
    const count = /\scount\s*=\s*["'](\d+)["']/u.exec(head);
    const end = endTagStart(t, list);
    return [
      ...(count === null ? [] : [{ from: start, to: start + head.length, text: head.replace(count[0], ` count="${Number(count[1]) + 1}"`) }]),
      { from: end, to: end, text },
    ];
  };
  const entry = `<${p}bk><${p}rc t="${kind}" v="0"/></${p}bk>`;
  const first = after("cellMetadata", "valueMetadata", "extLst");
  const last = after("valueMetadata", "extLst");
  const type = `<${p}metadataType ${KIND}/>`;
  const start = t.start[all[0] ?? -1] ?? endTagStart(t, t.root);
  return [
    ...(types === undefined ? [{ from: start, to: start, text: `<${p}metadataTypes count="1">${type}</${p}metadataTypes>` }] : into(types, type)),
    { from: first, to: first, text: future(p) },
    ...(cells === undefined ? [{ from: last, to: last, text: `<${p}cellMetadata count="1">${entry}</${p}cellMetadata>` }] : into(cells, entry)),
  ];
}
