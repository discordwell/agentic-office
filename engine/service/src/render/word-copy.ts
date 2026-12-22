// A Word file as ao's drawings hand it to LibreOffice: a copy that LibreOffice draws as Word shows the file. Three things
// it draws otherwise (measured, LibreOffice 24.2). A chapter's number in a caption, "STYLEREF 1 \\s", it draws as the
// heading's words, "Figure Care-2", and a count begun anew in each chapter, "SEQ Figure \\s 1", it carries on: such a
// field becomes one it does not know, whose words it draws as the file has them. A table whose cells alone have widths
// it draws with equal columns (widthsAsked): its columns get the cells'. Two tables with nothing between them it draws
// as one, all as wide as the last and where that stands: a line of no height parts them. The file itself is never changed.
import type { OpenDocument } from "@agentic-office/contracts";
import type { OfficeConverter } from "@agentic-office/contracts/render";
import { DEFAULT_LIMITS, mainDocumentPart, openPackage, replaceParts, savePackage } from "../core/opc/index.ts";
import { attr, child, children, gridWidths, namedPart, widthsAsked, type Named } from "../core/wml/index.ts";
import { attributesOf, elementRange, prefixOf, spliceXml, tagName, textContent, type XmlSplice } from "../core/xml/index.ts";

const BY_CHAPTER = /^\s*(?:STYLEREF|SEQ)\s(?:.*\s)?\\s(?:\s|$)/iu;
/** A code of an add-in: LibreOffice keeps the words of one it does not know. */
const KEPT = " ADDIN ao ";

function codeSplices({ t, name }: Named, i: number): XmlSplice[] {
  if (name[i] === "w:instrText") {
    if (!BY_CHAPTER.test(textContent(t, i))) return [];
    const { from, to } = elementRange(t, i);
    const tag = tagName(t, i);
    return [{ from, to, text: `<${tag} xml:space="preserve">${KEPT}</${tag}>` }];
  }
  return attributesOf(t, i).flatMap((a) =>
    a.name.endsWith("instr") && BY_CHAPTER.test(a.raw) ? [{ from: a.valueStart, to: a.valueEnd, text: KEPT }] : [],
  );
}

function gridSplices(n: Named, tbl: number): XmlSplice[] {
  const asked = widthsAsked(n, tbl);
  const grid = n.name.indexOf("w:tblGrid", tbl);
  if (asked === null || grid < 0) return [];
  const { from, to } = elementRange(n.t, grid);
  const tag = tagName(n.t, grid);
  const p = prefixOf(tag) === "" ? "" : `${prefixOf(tag)}:`;
  return [{ from, to, text: `<${tag}>${asked.map((w) => `<${p}gridCol ${p}w="${w}"/>`).join("")}</${tag}>` }];
}

/** A paragraph that takes no room to speak of. */
const hair = (p: string): string => `<${p}p><${p}pPr><${p}spacing ${p}before="0" ${p}after="0" ${p}line="20" ${p}lineRule="exact"/><${p}rPr><${p}sz ${p}val="2"/></${p}rPr></${p}pPr></${p}p>`;
/** How wide a table is and where it stands, as far as its own settings say. */
function standing(n: Named, tbl: number): string {
  const jc = child(n, child(n, tbl, "w:tblPr"), "w:jc");
  return `${(widthsAsked(n, tbl) ?? gridWidths(n, tbl)).reduce((a, b) => a + b, 0)} ${jc < 0 ? "" : (attr(n, jc, "w", "val") ?? "")}`;
}

/** What parts a table from another that stands right under it, of another width or in another place. */
function partSplices(n: Named, tbl: number): XmlSplice[] {
  const beside = children(n, n.t.parent[tbl] ?? -1);
  const next = beside.slice(beside.indexOf(tbl) + 1).find((c) => !/^w:(?:bookmark|proofErr)/u.test(n.name[c] ?? ""));
  if (next === undefined || n.name[next] !== "w:tbl" || standing(n, tbl) === standing(n, next)) return [];
  const { to } = elementRange(n.t, tbl);
  const prefix = prefixOf(tagName(n.t, tbl));
  return [{ from: to, to, text: hair(prefix === "" ? "" : `${prefix}:`) }];
}

/** The document with those fields and tables as LibreOffice draws them right, or `doc` itself where it has none. */
export function drawnWord(doc: OpenDocument): OpenDocument {
  const part = mainDocumentPart(doc);
  const n = namedPart(doc, part);
  if (n === null) return doc;
  const splices = n.name.flatMap((name, i) => {
    if (name === "w:tbl") return [...gridSplices(n, i), ...partSplices(n, i)];
    return name === "w:instrText" || name === "w:fldSimple" ? codeSplices(n, i) : [];
  });
  if (splices.length === 0) return doc;
  const r = replaceParts(doc, [{ part, text: spliceXml(n.t.source, splices) }]);
  return r.ok ? r.doc : doc;
}

/** `converter` given each Word file as drawnWord makes it. */
export const wordConverter = (converter: OfficeConverter): OfficeConverter => ({
  convert(input, target, deadlineMs) {
    if (!/\.do[ct][xm]$/iu.test(input.name)) return converter.convert(input, target, deadlineMs);
    const opened = openPackage(input.bytes, DEFAULT_LIMITS);
    const drawn = opened.ok ? drawnWord(opened.doc) : null;
    const same = !opened.ok || drawn === null || drawn === opened.doc;
    return converter.convert(same ? input : { ...input, bytes: savePackage(drawn) }, target, deadlineMs);
  },
});
