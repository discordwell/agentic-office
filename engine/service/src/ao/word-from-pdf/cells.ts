// The words of a table a PDF sets in another font or size than its body text: the cells of the finished Word file take
// a style of their own, "Table Text", whose line in styles.md changes them all. The folder's lines have no word for a
// cell's type. Tables set in different ways take a style each.
import { inProperties } from "./markup.ts";
import type { Face } from "./types.ts";

/** A font as the Word file names it, "" for body text's, and a size in points. */
export type CellFace = Pick<Face, "font" | "size">;

const keyOf = (f: CellFace): string => `${f.font}|${f.size}`;

/** Each way the tables are set, the one most tables have first, by its style's number. */
function waysOf(tables: readonly (CellFace | null)[]): Map<string, { readonly face: CellFace; readonly id: string; readonly name: string }> {
  const counts = new Map<string, { face: CellFace; n: number }>();
  for (const f of tables) if (f !== null) counts.set(keyOf(f), { face: f, n: (counts.get(keyOf(f))?.n ?? 0) + 1 });
  const ways = [...counts].sort((a, b) => b[1].n - a[1].n);
  return new Map(
    ways.map(([key, { face }], k) => [key, { face, id: `TableText${k === 0 ? "" : k + 1}`, name: `Table Text${k === 0 ? "" : ` ${k + 1}`}` }]),
  );
}

/** The document's tables, each paragraph of one set otherwise than body text in its style. */
export function celled(xml: string, tables: readonly (CellFace | null)[]): string {
  const ways = waysOf(tables);
  let k = 0;
  return xml.replace(/<w:tbl>[\s\S]*?<\/w:tbl>/gu, (table) => {
    const face = tables[k++] ?? null;
    const way = face === null ? undefined : ways.get(keyOf(face));
    if (way === undefined) return table;
    return table.replace(/<w:p(?: [^>]*)?>[\s\S]*?<\/w:p>/gu, (p) => inProperties(p, (own) => `<w:pStyle w:val="${way.id}"/>${own}`));
  });
}

/** The styles part with the tables' own after its last: body text's but for the type, its lines single. */
export function withCellStyles(xml: string, tables: readonly (CellFace | null)[]): string {
  const styles = [...waysOf(tables).values()].map(({ face, id, name }) => {
    const font = face.font === "" ? "" : `<w:rFonts ${["ascii", "hAnsi", "eastAsia", "cs"].map((slot) => `w:${slot}="${face.font}"`).join(" ")}/>`;
    const size = Math.round(face.size * 2);
    return (
      `<w:style w:type="paragraph" w:customStyle="1" w:styleId="${id}"><w:name w:val="${name}"/><w:basedOn w:val="Normal"/><w:qFormat/>` +
      `<w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr><w:rPr>${font}<w:sz w:val="${size}"/><w:szCs w:val="${size}"/></w:rPr></w:style>`
    );
  });
  return styles.length === 0 ? xml : xml.replace("</w:styles>", () => `${styles.join("")}</w:styles>`);
}
