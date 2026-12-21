// @agentic-office/service/ao/word-from-pdf: a Word file's text form read from a PDF's model, for ao new --from. No
// renderer and no OCR: the PDF reader's lines and blocks (core/pdf/read) give the words, headings, lists, tables and
// page set-up; folder.ts writes them as the lines a body.md save and a styles.md save take, so the one Word writer
// writes the file. A page that is a picture of a page has no words to give, and says so.
import { PDF_ENCRYPTED_WORDS, type PdfEngine } from "@agentic-office/contracts";
import type { Entropy } from "@agentic-office/types";
import { mintPdfAnchors } from "../../core/anchors/index.ts";
import table from "../../core/fit/metrics.generated.json" with { type: "json" };
import { readForm } from "../../core/pdf/form/index.ts";
import { openPdfFile } from "../../core/pdf/objects/index.ts";
import { readPdf, type PdfModel, type TextBlock } from "../../core/pdf/read/index.ts";
import { pageUnits, runningBlocks, withoutRepeatedHeads, type Unit } from "./read.ts";
import { saidOf } from "./said.ts";
import { shapeUnits } from "./shape.ts";
import { swapsOf, wordFont } from "./looks.ts";
import { sectioned } from "./sections.ts";
import type { NotCarried, PageSetup, StyleLook, UnseenText, WordBlock } from "./types.ts";

export { bodyText, pageText, setupWords, stylesText } from "./folder.ts";
export { pagesWords } from "./said.ts";
export type { NotCarried, PageSetup, StyleLook, WordBlock } from "./types.ts";

export type FromPdf =
  | { readonly ok: false; readonly why: string }
  | {
      readonly ok: true;
      readonly blocks: readonly WordBlock[];
      /** The last section's page set-up, the end line's; each other section's is its section break's. */
      readonly setup: PageSetup;
      /** Each style's look by its name: Normal, Title, Heading 1 to 3. */
      readonly looks: ReadonlyMap<string, StyleLook>;
      readonly said: readonly string[];
    };

/**
 * A Word line spacing for a baseline pitch over size, in the font's own single spacing (its ascender, descender and
 * line gap, as Word and LibreOffice set a single line), to the nearest common one.
 */
function lineSpacing(pitch: number | null, font: string): number | null {
  if (pitch === null) return null;
  const row = table.faces.find((f) => f.microsoft === font && !f.bold && !f.italic);
  const single =
    row === undefined ? 1.15 : (row.hhea.ascender - row.hhea.descender + row.hhea.lineGap) / row.unitsPerEm;
  const x = pitch / single;
  const common = [1, 1.08, 1.15, 1.5, 2].find((c) => Math.abs(c - x) <= 0.03);
  return common ?? Math.round(x * 100) / 100;
}

/** Pages whose body lines stand in two columns: three lines or more each side of the middle, few across it. */
function columnPages(units: readonly Unit[]): number[] {
  const pages = new Map<number, Unit["lines"][number][]>();
  for (const u of units)
    if (u.k === "text" || u.k === "item") pages.set(u.page, [...(pages.get(u.page) ?? []), ...u.lines]);
  return [...pages].flatMap(([page, lines]) => {
    const x0 = Math.min(...lines.map((l) => l.rect.x0));
    const x1 = Math.max(...lines.map((l) => l.rect.x1));
    const mid = (x0 + x1) / 2;
    const left = lines.filter((l) => l.rect.x1 < mid - 4).length;
    const right = lines.filter((l) => l.rect.x0 > mid + 4).length;
    return left >= 3 && right >= 3 && left + right >= 0.8 * lines.length ? [page] : [];
  });
}

/** A word of a page's head or foot is its number: the line holds the page's number as a word of its own. */
const holdsNumber = (text: string, page: number): boolean =>
  new RegExp(`(?:^|\\D)${page}(?:\\D|$)`, "u").test(text);

/**
 * The running heads and feet the body leaves out, each once, and the pages that print their number: the reader's
 * header, footer and page number blocks, those `running` adds, and the lines a tagged file marks as pagination (its
 * stamps). Lines alike but for their digits are one head; they number their pages where the digits change from page
 * to page and each holds its page's number ("Page 2 of 5"), and are a head that holds a number where they do not
 * ("Report 2026-14").
 */
function leftOut(model: PdfModel, running: ReadonlySet<TextBlock>) {
  const groups = new Map<string, { text: string; page: number; number: boolean }[]>();
  const put = (text: string, page: number, number = false): void => {
    const words = text.trim();
    const key = words.replace(/\d+/gu, "#");
    groups.set(key, [...(groups.get(key) ?? []), { text: words, page, number }]);
  };
  model.pages.forEach((p, k) => {
    for (const b of p.blocks)
      if (b.kind === "page_number") put(b.text, k + 1, true);
      else if (b.kind === "header" || b.kind === "footer" || running.has(b)) put(b.text, k + 1);
    for (const st of p.stamps) put(st.text, k + 1);
  });
  const heads: string[] = [];
  const numbered = new Set<number>();
  let numberedAs: string | null = null;
  for (const all of groups.values()) {
    const varies = new Set(all.map((e) => e.text)).size > 1;
    const numbers = all.some((e) => e.number) || (varies && all.every((e) => holdsNumber(e.text, e.page)));
    if (!numbers) heads.push(all[0]?.text ?? "");
    else for (const e of all) numbered.add(e.page);
    const named = all.find((e) => /\p{L}/u.test(e.text));
    if (numbers && numberedAs === null && named !== undefined) numberedAs = named.text;
  }
  return { running: heads, numbered: [...numbered].sort((a, b) => a - b), numberedAs };
}

/** Why a PDF none of whose pages has words makes no Word file: a scan's words need OCR, which ao does not do. */
function noWords(source: string, pages: number, scans: number): string {
  const ocr = "reading a scan's words needs OCR, which ao does not do";
  const why =
    scans === 0
      ? `has no words on ${pages === 1 ? "its one page" : `any of its ${pages} pages`}, so a Word file made from it would hold none`
      : scans < pages
        ? `has no words on any of its ${pages} pages, and ${scans} of them are pictures of pages (scans): ${ocr}`
        : `has no words: ${pages === 1 ? "its one page is a picture of a page" : `each of its ${pages} pages is a picture of a page`} (a scan), and ${ocr}`;
  return `${source} ${why}. Nothing was made.`;
}

export function wordFromPdf(
  model: PdfModel,
  names: { readonly file: string; readonly source: string },
): FromPdf {
  const running = runningBlocks(model);
  const scans = model.pages.flatMap((p, k) => (p.text === "scanned" ? [k + 1] : []));
  const units = withoutRepeatedHeads(
    model.pages.flatMap((p, k) => (p.text === "scanned" ? [] : pageUnits(p, k + 1, running))),
  );
  const pages = model.pages.length;
  if (units.length === 0) return { ok: false, why: noWords(names.source, pages, scans.length) };
  const shaped = shapeUnits(units, model);
  const { blocks, sections } = sectioned(model, units, shaped.blocks);
  const setup = sections.at(-1)?.setup ?? sections[0].setup;
  const looks = new Map<string, StyleLook>();
  if (shaped.body !== null)
    looks.set("Normal", {
      face: shaped.body,
      pitch: lineSpacing(shaped.pitch, wordFont(shaped.body.font).to),
      after: shaped.after,
    });
  if (shaped.title !== null) looks.set("Title", { face: shaped.title, ...shaped.space.get("title") });
  if (shaped.subtitle !== null) looks.set("Subtitle", { face: shaped.subtitle, ...shaped.space.get("subtitle") });
  for (const [level, face] of shaped.headings) looks.set(`Heading ${level}`, { face, ...shaped.space.get(level) });
  const not: NotCarried = {
    scans,
    tables: shaped.tables,
    columns: columnPages(units),
    ...leftOut(model, running),
    blank: model.pages.flatMap((p, k) => (p.blank ? [k + 1] : [])),
    layered: model.pages.flatMap((p, k) => (p.text === "ocr_layer" ? [k + 1] : [])),
    pictures: model.pages.flatMap((p, k) =>
      p.text !== "scanned" && p.text !== "ocr_layer" && p.images.length > 0 ? [k + 1] : [],
    ),
    fonts: swapsOf([shaped.body, shaped.title, shaped.subtitle, ...shaped.headings.values()]),
    unseen: model.hidden.filter((h): h is UnseenText => "page" in h),
    notes: model.notes.map((n) => model.pages.findIndex((p) => p.key === n.page) + 1),
    attachments: model.attachments.map((a) => a.name),
  };
  const body =
    shaped.body === null ? null : [wordFont(shaped.body.font).to, `${shaped.body.size} pt`].filter((w) => w !== "").join(" ");
  const said = saidOf({ ...names, pages }, blocks, sections, body, not);
  return { ok: true, blocks, setup, looks, said };
}

/** A PDF's bytes read and made a Word file's text form; a PDF that will not open says why, as ao open does. */
export async function wordFromPdfBytes(
  bytes: Uint8Array,
  engine: PdfEngine,
  entropy: Entropy,
  names: { readonly file: string; readonly source: string },
): Promise<FromPdf> {
  const opened = await openPdfFile(bytes, engine);
  if (!opened.ok) {
    const r = opened.refusal;
    return {
      ok: false,
      why:
        r.reason === "encrypted"
          ? `${names.source} is encrypted, and ${PDF_ENCRYPTED_WORDS[r.case]}: nothing was made.`
          : `${names.source} cannot be read as a PDF (${r.reason.replace("_", " ")}: ${r.detail}): nothing was made.`,
    };
  }
  try {
    return wordFromPdf(await readPdf(opened, { anchors: mintPdfAnchors(entropy), form: readForm }), names);
  } finally {
    opened.engine.close();
  }
}
