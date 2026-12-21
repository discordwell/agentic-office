// The receipt of a Word file made from a PDF, in a reader's words: what it holds, then, each only when true, what it
// does not carry as the PDF has it, by page, so nothing is missing without a word.
import { setupWords } from "./folder.ts";
import type { FontSwap, NotCarried, PageSetup, WordBlock } from "./types.ts";

const plural = (n: number, one: string, many = `${one}s`): string =>
  `${n === 0 ? "no" : n} ${n === 1 ? one : many}`;

/** "Page 3", "Pages 3 and 5": a sentence's first words. */
const pagesFirst = (pages: readonly number[]): string => {
  const w = pagesWords(pages);
  return w.charAt(0).toUpperCase() + w.slice(1);
};

/** "page 3", "pages 3 and 5", "pages 2, 4 and 6". */
export function pagesWords(pages: readonly number[]): string {
  const p = [...new Set(pages)].sort((a, b) => a - b);
  if (p.length === 1) return `page ${p[0]}`;
  return `pages ${p.slice(0, -1).join(", ")} and ${p.at(-1)}`;
}

/** The lists among the blocks: runs of items. */
function listCount(blocks: readonly WordBlock[]): number {
  let n = 0;
  blocks.forEach((b, k) => {
    if (b.k === "item" && blocks[k - 1]?.k !== "item") n++;
  });
  return n;
}

const fontSaid = (s: FontSwap): string =>
  s.sameWidths
    ? `${s.from}, a font of the PDF, is set as ${s.to}, which has its widths.`
    : `${s.from}, a font of the PDF, is not one Word has: it is set as ${s.to}, the nearest ao knows, so lines may end elsewhere.`;

/** The receipt's lines. */
export function saidOf(
  names: { readonly file: string; readonly source: string; readonly pages: number },
  blocks: readonly WordBlock[],
  setup: PageSetup,
  body: string | null,
  not: NotCarried,
): string[] {
  const count = (k: WordBlock["k"]): number => blocks.filter((b) => b.k === k).length;
  const title = count("title") > 0 ? "a title, " : "";
  const out = [
    `${names.file}: made from ${names.source} (${plural(names.pages, "page")}): ${title}${plural(count("heading"), "heading")}, ${plural(count("paragraph"), "paragraph")}, ${plural(listCount(blocks), "list")}.`,
    `Its page set-up is the PDF's: ${setupWords(setup).replace(" · ", ", ")}${body === null ? "" : `; body text ${body}`}.`,
  ];
  if (not.scans.length > 0) {
    const [are, scans, their, pages, pictures] =
      not.scans.length === 1
        ? ["is a picture of a page", "a scan", "its", "page is", "a picture"]
        : ["are pictures of pages", "scans", "their", "pages are", "pictures"];
    out.push(
      `${pagesFirst(not.scans)} ${are} (${scans}): none of ${their} words are in the Word file, and the ${pages} not in it as ${pictures} either; reading them needs OCR, which ao does not do.`,
    );
  }
  for (const t of not.tables)
    out.push(
      `The table on page ${t.page} (${plural(t.rows, "row")}) is written as paragraphs, a row a paragraph, its cells apart by tabs: rebuild it as a table in body.md.`,
    );
  if (not.columns.length > 0)
    out.push(
      `${pagesFirst(not.columns)} ${not.columns.length === 1 ? "is" : "are"} set in columns: read down each column and laid as one.`,
    );
  if (not.running.length > 0 || not.numbered.length > 0) {
    const heads = not.running.map((r) => `"${r}"`).join(", ");
    const form = not.numberedAs === null ? "" : `"${not.numberedAs}", `;
    const numbers = not.numbered.length > 0 ? `page numbers (${form}${pagesWords(not.numbered)})` : "";
    const what = [heads === "" ? "" : `running heads and feet ${heads}`, numbers].filter((w) => w !== "");
    out.push(
      `Left out of the body: ${what.join(", and ")}; the Word file has no header or footer for them (header-footer.md makes one).`,
    );
  }
  if (not.pictures.length > 0)
    out.push(`The pictures on ${pagesWords(not.pictures)} are not in the Word file.`);
  out.push(...not.fonts.map(fontSaid));
  return out;
}
