// What Word stops at in a file's package: a header or a footer the text names whose part is not there or has another
// type, a part that [Content_Types].xml gives no type, as a picture of a kind it does not list, and a link whose
// address the file does not hold. Each was tried in Word for Mac 16, which opens a file whose picture is not there.
import type { OpenDocument } from "@agentic-office/contracts";
import type { PartName } from "@agentic-office/types";
import { CONTENT_TYPES_PART, mainDocumentPart, packageParts, relationshipsOf, textContent } from "../../core/index.ts";
import { attr, nameElements, type Named } from "../../core/wml/index.ts";
import { cut, some, type Finding } from "./things.ts";

export const refused = (key: string, at: string, seen: string, fix: string): Finding => ({ key: `stops Word ${key}`, at, seen: `Word does not open this file as it is: ${seen}`, fix, rank: 0 });

const OF_ITSELF = /\.rels$/iu;
const relOf = (n: Named, i: number): string => attr(n, i, "r", "id") ?? "";
/** The part's own words for a place: the text, or a header by its file. */
const placeOf = (doc: OpenDocument, part: string): string => (part === mainDocumentPart(doc) ? "the text" : part);
const relsOf = (part: string): string => part.replace(/([^/]+)$/u, "_rels/$1.rels");

/** Links by an id that the part's relationships do not hold. */
function looseLinks(doc: OpenDocument, part: PartName, n: Named): Finding[] {
  const known = new Set(relationshipsOf(doc, part).map((r) => r.id));
  const loose = n.name.flatMap((name, i) => {
    const id = name === "w:hyperlink" ? relOf(n, i) : "";
    return id === "" || known.has(id) ? [] : [{ id, words: cut(textContent(n.t, i)) }];
  });
  const [first] = loose;
  if (first === undefined) return [];
  const words = [...new Set(loose.map((l) => l.words).filter((w) => w.trim() !== ""))];
  const [is, them] = loose.length === 1 ? ["the link has", "it"] : ["the links have", "them"];
  return [refused("link", words.length === 0 ? placeOf(doc, part) : some(words.map((w) => `"${w}"`)), `${is} an r:id ("${first.id}") that ${relsOf(part)} does not hold`, `Give ${them} the address there, or take ${them} off the words`)];
}

/** Headers and footers the text's sections name: gone from the file, or of another type. */
function edges(doc: OpenDocument, n: Named): Finding[] {
  const main = mainDocumentPart(doc);
  const parts = new Map(packageParts(doc).map((p) => [String(p.name).toLowerCase(), p]));
  const rels = new Map(relationshipsOf(doc, main).map((r) => [r.id, r]));
  const out = new Map<string, Finding>();
  for (const [i, name] of n.name.entries()) {
    const kind = /^w:(header|footer)Reference$/u.exec(name)?.[1];
    const rel = kind === undefined ? undefined : rels.get(relOf(n, i));
    if (kind === undefined || rel === undefined || rel.external || rel.part === null) continue;
    const part = parts.get(rel.part.toLowerCase());
    const type = `application/vnd.openxmlformats-officedocument.wordprocessingml.${kind}+xml`;
    if (part === undefined) out.set(rel.part, refused("edge gone", `the page's ${kind}`, `${rel.part} is named as it and is not in the file`, `Put it in the file, or take out the <w:${kind}Reference> and the relationship that name it`));
    else if (part.contentType !== null && !part.contentType.includes(`.${kind}+xml`)) out.set(rel.part, refused("edge type", `the page's ${kind}`, `${CONTENT_TYPES_PART} gives ${rel.part} no type of a ${kind}`, `Add <Override PartName="/${rel.part.replace(/^\//u, "")}" ContentType="${type}"/> there`));
  }
  return [...out.values()];
}

/** Parts that something in the file leads to and that have no type. */
function untyped(doc: OpenDocument): Finding[] {
  const parts = packageParts(doc);
  const led = new Set(parts.flatMap((p) => relationshipsOf(doc, p.name).flatMap((r) => (r.external || r.part === null ? [] : [r.part.toLowerCase()]))));
  const bare = parts.filter((p) => p.contentType === null && led.has(p.name.toLowerCase()) && !OF_ITSELF.test(p.name));
  const kinds = [...new Set(bare.map((p) => /\.([^./]+)$/u.exec(p.name)?.[1] ?? ""))].filter((k) => k !== "");
  if (bare.length === 0) return [];
  return [refused("type", some(bare.map((p) => p.name)), `${CONTENT_TYPES_PART} gives ${bare.length === 1 ? "it" : "them"} no type`, kinds.length === 0 ? "Give each its type there" : `Add a <Default> for ${some(kinds.map((k) => `.${k}`))} there (a .png's is <Default Extension="png" ContentType="image/png"/>)`)];
}

export function partStops(doc: OpenDocument): Finding[] {
  const main = mainDocumentPart(doc);
  const read = packageParts(doc).flatMap((p) => (p.xml === null || !/\.wordprocessingml\.|ms-word\./iu.test(p.contentType ?? "") ? [] : [[p.name, nameElements(p.xml.tokens)] as const]));
  return [...read.filter(([name]) => name === main).flatMap(([, n]) => edges(doc, n)), ...untyped(doc), ...read.flatMap(([name, n]) => looseLinks(doc, name, n))];
}
