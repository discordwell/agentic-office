// A Word file of several sections with headers and footers, and what the pages of each section show of them.
import { over, related } from "./over.ts";
import { para, partOf, run, word, type Made } from "./word.ts";

export const PAGE =
  '<w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/>';
const R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const W = `xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="${R}"`;
type Kind = "header" | "footer";
type On = "default" | "first" | "even";
/** A section's own reference to the header or footer part named so. */
export const refers = (kind: Kind, name: string, on: On = "default"): string => `<w:${kind}Reference w:type="${on}" r:id="rId${name}"/>`;
/** A paragraph that ends a section, its last one, "" for an empty one; `own`: its references, `more`: its other properties. */
export const ends = (text: string, own = "", more: string = PAGE): string => para(text === "" ? "" : run(text), { props: `<w:sectPr>${own}${more}</w:sectPr>` });
/** The file of these blocks: its last section's references and properties, and each part by its name, a header where the name starts with H. */
export function sectioned(blocks: string, last: string, parts: Readonly<Record<string, string>>, { more = PAGE, ...made }: Made & { readonly more?: string } = {}): Uint8Array {
  const all = Object.entries(parts).map(([name, inner]) => ({ name, inner, kind: name.startsWith("H") ? "header" : "footer", root: name.startsWith("H") ? "hdr" : "ftr" }));
  const types = all.map((x) => `<Override PartName="/word/${x.name}.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.${x.kind}+xml"/>`);
  return over(word(blocks, made), {
    ...Object.fromEntries(all.map((x) => [`/word/${x.name}.xml`, `<w:${x.root} ${W}>${x.inner}</w:${x.root}>`])),
    "/[Content_Types].xml": (xml) => xml.replace("</Types>", `${types.join("")}</Types>`),
    "/word/_rels/document.xml.rels": related(all.map((x) => `<Relationship Id="rId${x.name}" Type="${R}/${x.kind}" Target="${x.name}.xml"/>`).join("")),
    "/word/document.xml": (xml) => xml.replace(/<w:sectPr>(?:(?!<w:sectPr>).)*<\/w:sectPr><\/w:body>/su, `<w:sectPr>${last}${more}</w:sectPr></w:body>`),
  });
}
/** The properties of each section, in order. */
export const sectionsOf = (file: Uint8Array): string[] => partOf(file).replace(/<w:sectPrChange.*?<\/w:sectPrChange>/gsu, "").match(/<w:sectPr\b.*?<\/w:sectPr>/gsu) ?? [];
/** The part that section `k` shows of a kind: its own, or the nearest one's before it. */
export function storyPart(file: Uint8Array, k: number, kind: Kind, on: On = "default"): string {
  const rels = partOf(file, "/word/_rels/document.xml.rels");
  for (const own of sectionsOf(file).slice(0, k + 1).reverse()) {
    const id = new RegExp(`<w:${kind}Reference [^>]*w:type="${on}"[^>]*>`, "u").exec(own)?.[0].match(/r:id="([^"]+)"/u)?.[1];
    const target = new RegExp(`Id="${id ?? "-"}"[^>]*Target="([^"]+)"`, "u").exec(rels)?.[1] ?? new RegExp(`Target="([^"]+)"[^>]*Id="${id ?? "-"}"`, "u").exec(rels)?.[1];
    if (target !== undefined) return `/word/${target}`;
  }
  return "";
}
const wordsIn = (xml: string): string => xml.replace(/<\?xml.*?\?>\s*/u, "").replace(/<w:instrText.*?<\/w:instrText>|<w:del [^>]*>.*?<\/w:del>/gsu, "").replace(/<[^>]*>/gu, "");
/** What each section's pages show, its header's words and its footer's. */
export const shown = (file: Uint8Array): string[][] =>
  sectionsOf(file).map((_, k) => (["header", "footer"] as const).map((kind) => (storyPart(file, k, kind) === "" ? "" : wordsIn(partOf(file, storyPart(file, k, kind))))));
