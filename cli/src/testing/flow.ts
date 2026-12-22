// The body of a saved file as its blocks stand: each paragraph's words, and each table as one block of its rows.
import { wordsOf } from "./word-links.ts";

const TABLE = /<w:tbl>(?:(?!<w:tbl>).)*?<\/w:tbl>/gsu;
const PARAGRAPH = /<w:p(?: [^>]*)?\/>|<w:p(?: [^>]*)?>.*?<\/w:p>/gsu;
const paragraphs = (xml: string): string[] => (xml.match(PARAGRAPH) ?? []).map(wordsOf);

/** A table as "[a | b / c | d]", a cell's paragraphs joined by "¶"; one in a cell stands there the same way. */
const tableWords = (xml: string): string => {
  const rows = (xml.match(/<w:tr[ >].*?<\/w:tr>/gsu) ?? []).map((r) =>
    (r.match(/<w:tc>.*?<\/w:tc>/gsu) ?? []).map((c) => paragraphs(c).join("¶")).join(" | "),
  );
  return `[${rows.join(" / ")}]`;
};

/** The blocks of a main part, in order. */
export function flowOf(xml: string): string[] {
  let body = xml.replace(/^.*?<w:body>/su, "");
  for (let was = ""; was !== body; ) {
    was = body;
    body = body.replace(TABLE, (t) => `<w:p><w:r><w:t>${tableWords(t)}</w:t></w:r></w:p>`);
  }
  return paragraphs(body);
}
