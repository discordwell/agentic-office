// What a save of an earlier ao left broken in a workbook, put right in the draft before anything is edited, so that the
// next save writes it whatever else it changes: a sheet with a second list of its tables, which Excel repairs by taking
// tables out, and a drawing of notes whose shapes name prefixes nothing binds, at which Excel does not open the file.
import type { OpenDocument } from "@agentic-office/contracts";
import type { PartName } from "@agentic-office/types";
import { packageParts, partBytes, replaceParts, type PartEdit } from "../opc/index.ts";
import { childrenNamed, listSplices, removal, roundTokens, tokensOf } from "../refs/sheet-xml.ts";
import { decodeXmlBytes, elementRange, encodeUtf8, spliceXml, tokenizeXml, type XmlTokens } from "../xml/index.ts";

/** The prefixes notes' shapes are written with, and what they stand for. */
const DRAWN: Readonly<Record<string, string>> = {
  v: "urn:schemas-microsoft-com:vml",
  o: "urn:schemas-microsoft-com:office:office",
  x: "urn:schemas-microsoft-com:office:excel",
};

/** The sheet with the tables of all its lists in the first; null for one that has one list or none. */
export function oneTableList(t: XmlTokens): string | null {
  const [first, ...more] = childrenNamed(t, t.root, "tableParts");
  if (first === undefined || more.length === 0) return null;
  const items = (list: number): string[] =>
    childrenNamed(t, list, "tablePart").map((el) => t.source.slice(elementRange(t, el).from, elementRange(t, el).to));
  const had = items(first);
  const added = [...new Set(more.flatMap(items))].filter((i) => !had.includes(i));
  return spliceXml(t.source, [
    ...listSplices(t, "tableParts", added.join(""), [], had.length + added.length),
    ...more.map((list) => removal(t, list)),
  ]);
}

/** The drawing with each prefix of notes' shapes that it leaves unbound declared on its root; null for one that parses. */
export function boundDrawing(text: string): string | null {
  let out = text;
  for (const _ of Object.keys(DRAWN)) {
    const read = tokenizeXml(out);
    if (read.ok) break;
    const prefix = /prefix (\w+) is not bound/u.exec(read.fault.detail)?.[1] ?? "";
    const ns = DRAWN[prefix];
    if (ns === undefined) return null;
    out = out.replace(/<[^\s/>?!]+/u, (root) => `${root} xmlns:${prefix}="${ns}"`);
  }
  return out !== text && tokenizeXml(out).ok ? out : null;
}

function drawingEdit(doc: OpenDocument, part: PartName): PartEdit | null {
  const held = partBytes(doc, part);
  const read = held?.ok === true ? decodeXmlBytes(held.bytes) : null;
  const text = read?.ok === true ? boundDrawing(read.text) : null;
  return text === null ? null : { part, bytes: encodeUtf8(text) };
}

/** The edits that put right what is so broken in the workbook's sheets and drawings; none where nothing is. */
export function mends(doc: OpenDocument, sheets: readonly PartName[]): PartEdit[] {
  const lists = sheets.flatMap((part): PartEdit[] => {
    const round = roundTokens(doc, part);
    if (childrenNamed(round, round.root, "tableParts").length < 2) return [];
    const text = oneTableList(tokensOf(doc, part));
    return text === null ? [] : [{ part, text }];
  });
  return [...lists, ...packageParts(doc).flatMap(({ name }) => (/\.vml$/iu.test(name) ? (drawingEdit(doc, name) ?? []) : []))];
}

/** The workbook so mended; `doc` itself where nothing is broken so. */
export function mended(doc: OpenDocument, sheets: readonly PartName[]): OpenDocument {
  const edits = mends(doc, sheets);
  const r = edits.length === 0 ? null : replaceParts(doc, edits);
  return r?.ok === true ? r.doc : doc;
}
