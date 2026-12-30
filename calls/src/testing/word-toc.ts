// A Word file's list of contents: the field with its entries as Word writes it, the styles they are in, and an entry read back.
import { laidOut } from "./word-folder.ts";
import { para, run } from "./word.ts";

const fld = (type: string): string => `<w:r><w:fldChar w:fldCharType="${type}"/></w:r>`;
const TABS = '<w:tabs><w:tab w:val="right" w:leader="dot" w:pos="9000"/></w:tabs>';
/** An entry: its level, its words and the page it shows, "" for none. */
export type Entry = readonly [level: number, words: string, page: string];
/** A list of these entries, its field begun in the first one's paragraph and ended in the last's. */
export const toc = (entries: readonly Entry[], instr = 'TOC \\o "1-3" \\h \\z \\u'): string =>
  entries
    .map(([level, words, page], k) => {
      const begin = k === 0 ? `${fld("begin")}<w:r><w:instrText xml:space="preserve"> ${instr} </w:instrText></w:r>${fld("separate")}` : "";
      const shown = `<w:r><w:t xml:space="preserve">${words}</w:t>${page === "" ? "" : `<w:tab/><w:t>${page}</w:t>`}</w:r>`;
      return para(`${begin}${shown}${k === entries.length - 1 ? fld("end") : ""}`, { props: `<w:pStyle w:val="TOC${level}"/>${TABS}` });
    })
    .join("");
/** Word's styles of the entries, and the one of the list's title. */
export const TOC_STYLES: string =
  [1, 2, 3].map((k) => `<w:style w:type="paragraph" w:styleId="TOC${k}"><w:name w:val="toc ${k}"/><w:basedOn w:val="Normal"/></w:style>`).join("") +
  '<w:style w:type="paragraph" w:styleId="TOCHeading"><w:name w:val="TOC Heading"/><w:basedOn w:val="Heading1"/><w:next w:val="Normal"/><w:pPr><w:outlineLvl w:val="9"/></w:pPr></w:style>';
/** A paragraph of a style. */
export const styled = (style: string, text: string): string => para(run(text), { props: `<w:pStyle w:val="${style}"/>` });

/** The entries of the file's lists as each shows: its words, "⇥" and its page. */
export const entries = async (file: Uint8Array): Promise<string[]> =>
  [...((await laidOut(file)).get("body.md") ?? "").matchAll(/⟦field TOC: "((?:[^"\\]|\\.)*)"⟧/gu)].map((m) => m[1] ?? "");
