// @agentic-office/service/ao/word-from-pdf: a Word file's text form read from a PDF's model, for ao new --from. No
// renderer and no OCR: the PDF reader's lines and blocks (core/pdf/read) give the words, headings, lists, tables and
// page set-up; folder.ts writes them as the lines a body.md save and a styles.md save take, so the one Word writer
// writes the file. A page that is a picture of a page has no words to give, and says so.
import { PDF_ENCRYPTED_WORDS, type PdfEngine } from "@agentic-office/contracts";
import type { Entropy } from "@agentic-office/types";
import { mintPdfAnchors } from "../../core/anchors/index.ts";
import { hasWidthsOf } from "../../core/fit/index.ts";
import table from "../../core/fit/metrics.generated.json" with { type: "json" };
import { readForm } from "../../core/pdf/form/index.ts";
import { fontFrom } from "../../core/pdf/fill/fonts.ts";
import type { ObjectDoc } from "../../core/pdf/objects/index.ts";
import { openPdf, readPdf, type PdfModel } from "../../core/pdf/read/index.ts";
import type { EngineChar } from "../../core/pdf/read/lines.ts";
import { readStructTree } from "../../core/pdf/read/tagged.ts";
import { taggedTables, type TaggedTable } from "../book-from-pdf/tagged.ts";
import { upright } from "./aslant.ts";
import type { Finish } from "./finish.ts";
import { itemized } from "./items.ts";
import { carriedIn, type Carried } from "./carried.ts";
import type { CellFace } from "./cells.ts";
import { printedWords, type Count, type OnPage } from "./count.ts";
import { inReadingOrder } from "./direction.ts";
import { withValues } from "./fields.ts";
import { headsOf } from "./head-lines.ts";
import { settled } from "./hyphens.ts";
import { withTables } from "./page-tables.ts";
import { picturePages, placesOf } from "./pictures.ts";
import { laned } from "./lanes.ts";
import { lettered } from "./letterless.ts";
import { pageUnits, type Unit } from "./read.ts";
import { runningOf } from "./running.ts";
import { OCR_FIRST, placesSaid, saidOf } from "./said.ts";
import { shapeUnits } from "./shape.ts";
import { withTextBoxes } from "./text-boxes.ts";
import { swapsOf, wordFont, type WidthsOf } from "./looks.ts";
import { sectioned, setupIn, type Section } from "./sections.ts";
import { strandsOf } from "./strands.ts";
import { withoutRepeatedHeads, withRowsOver } from "./table-ends.ts";
import { faceReader, familyOf } from "./text.ts";
import type { Face, NotCarried, PageSetup, StyleLook, UnseenText, WordBlock, WordList } from "./types.ts";

export { bodyText, pageText, setupWords, stylesText } from "./folder.ts";
export { lostWords } from "./count.ts";
export { finishedFile, type Finish } from "./finish.ts";
export { plainSaid, withoutMarks, type Plain } from "./plain.ts";
export { lostSaid, pagesWords } from "./said.ts";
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
      /** What lostWords holds the finished file against. */
      readonly count: Count;
      /** What finishedFile writes into the Word writer's file. */
      readonly finish: Finish;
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
  // Lines closer than their letters are high are no text's spacing: a slide's boxes drawn over one another.
  if (x < 0.7) return null;
  const common = [1, 1.08, 1.15, 1.5, 2].find((c) => Math.abs(c - x) <= 0.03);
  return common ?? Math.round(x * 100) / 100;
}

/**
 * Pages in columns the Word file has as one text: of widths that differ, or with three lines or more each side of the
 * middle, few across it.
 */
function columnPages(units: readonly Unit[]): number[] {
  const pages = new Map<number, Unit[]>();
  for (const u of units) if (u.k === "text" || u.k === "item") pages.set(u.page, [...(pages.get(u.page) ?? []), u]);
  return [...pages].flatMap(([page, own]) => {
    const laned = own.filter((u) => u.lane !== null);
    if (laned.length > 0) return laned.some((u) => u.lane?.of.look === null) ? [page] : [];
    const lines = own.flatMap((u) => u.lines);
    const x0 = Math.min(...lines.map((l) => l.rect.x0));
    const x1 = Math.max(...lines.map((l) => l.rect.x1));
    const mid = (x0 + x1) / 2;
    const left = lines.filter((l) => l.rect.x1 < mid - 4).length;
    const right = lines.filter((l) => l.rect.x0 > mid + 4).length;
    return left >= 3 && right >= 3 && left + right >= 0.8 * lines.length ? [page] : [];
  });
}

/** Why a PDF none of whose pages has words makes no Word file: a scan's words need OCR, which ao does not do. */
function noWords(source: string, pages: number, scans: number, typed: readonly OnPage[]): string {
  const ocr = "reading a scan's words needs OCR, which ao does not do";
  const why =
    scans === 0
      ? `has no words on ${pages === 1 ? "its one page" : `any of its ${pages} pages`}, so a Word file made from it would hold none`
      : scans < pages
        ? `has no words on any of its ${pages} pages, and ${scans} of them are pictures of pages (scans): ${ocr}`
        : `has no words: ${pages === 1 ? "its one page is a picture of a page" : `each of its ${pages} pages is a picture of a page`} (a scan), and ${ocr}`;
  const over = typed.length === 0 ? "" : ` The words typed over it as text boxes: ${placesSaid(typed)}.`;
  return `${source} ${why}. Nothing was made.${scans === 0 ? "" : ` ${OCR_FIRST}`}${over}`;
}

const widthsIn =
  (doc: ObjectDoc, model: PdfModel): WidthsOf =>
  (family, named) => {
    const fonts = [...model.fonts.values()].filter((f) => familyOf(f.baseFont) === family);
    return (
      fonts.length > 0 &&
      fonts.every((f) => {
        const font = fontFrom(doc, f.baseFont, { t: "ref", v: f.ref });
        return font !== null && hasWidthsOf(font, named);
      })
    );
  };

export function wordFromPdf(
  read: PdfModel,
  names: { readonly file: string; readonly source: string },
  widthsOf: WidthsOf,
  words: readonly OnPage[] = [],
  apart: Pick<NotCarried, "aslant" | "letterless"> = { aslant: [], letterless: [] },
  tablesOf: (model: PdfModel) => readonly TaggedTable[] = () => [],
): FromPdf {
  const { model: filled, form } = withValues(read);
  const { model: typed, boxes } = withTextBoxes(filled);
  const { model, mirrored } = inReadingOrder(typed);
  const running = runningOf(model);
  const pictured = picturePages(model, running.lines);
  const { scans } = pictured;
  const { units: headed, repeated } = withoutRepeatedHeads(
    model.pages.flatMap((p, k) => (p.text === "scanned" ? [] : pageUnits(p, k + 1, running.lines))),
  );
  const tabled = withTables(withRowsOver(headed), tablesOf(model), model, running.lines, faceReader(model));
  const units = itemized(laned(tabled.units, model.pages));
  const pages = model.pages.length;
  if (units.length === 0) return { ok: false, why: noWords(names.source, pages, scans.length, boxes.unplaced) };
  const shaped = shapeUnits(units, model);
  const whole = settled(shaped.blocks);
  const strands = strandsOf(running, model);
  const { blocks, sections } = sectioned(model, units, whole.blocks, strands, mirrored);
  const carried = carriedIn(running, strands, sections, pages);
  const last = sections.at(-1) ?? sections[0];
  const setup = setupIn(last, last.flows.at(-1) ?? null);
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
    ...pictured,
    stood: placesOf(scans, units),
    tables: shaped.tables,
    unsure: shaped.unsure,
    columns: columnPages(units),
    ...carried.left,
    form,
    ...apart,
    hyphened: whole.judged,
    typed: boxes,
    blank: model.pages.flatMap((p, k) => (p.blank ? [k + 1] : [])),
    layered: model.pages.flatMap((p, k) => (p.text === "ocr_layer" ? [k + 1] : [])),
    pictures: model.pages.flatMap((p, k) =>
      p.text !== "ocr_layer" && p.images.length > 0 && ![...scans, ...pictured.written].includes(k + 1) ? [k + 1] : [],
    ),
    fonts: swapsOf(
      [
        shaped.body,
        shaped.title,
        shaped.subtitle,
        ...shaped.headings.values(),
        ...strands.map((s) => s.face),
        ...blocks.map((b) => (b.k === "table" ? b.face : null)),
      ],
      widthsOf,
    ),
    unseen: model.hidden.flatMap((h): UnseenText[] =>
      h.fact === "layer_off"
        ? h.on.map(({ page, chars }) => ({ fact: h.fact, page, chars }))
        : "page" in h
          ? [h]
          : [],
    ),
    notes: model.notes.map((n) => model.pages.findIndex((p) => p.key === n.page) + 1),
    attachments: model.attachments.map((a) => a.name),
  };
  const tables = blocks.flatMap((b) => (b.k === "table" ? [cellFace(b.face, shaped.body)] : []));
  const body =
    shaped.body === null ? null : [wordFont(shaped.body.font).to, `${shaped.body.size} pt`].filter((w) => w !== "").join(" ");
  const said = saidOf({ ...names, pages }, blocks, sections, body, carried.heads, not);
  const count: Count = {
    printed: [...words, ...(form?.words ?? []), ...boxes.words],
    named: [...namedIn(carried, said), ...repeated, ...tabled.repeated, ...shaped.repeated],
    heads: carried.held,
    bullets: blocks.flatMap((b) => (b.k === "item" && b.bullet ? [b.label] : [])),
  };
  const finish = { lists: listsPlaced(shaped.lists, blocks, sections), heads: headsOf(sections, pages), tables, gaps: sections.flatMap(gapsOf), mirrored };
  return { ok: true, blocks, setup, looks, said, count, finish };
}

/** A table's font and size as its cells' style names them, where body text's are others: its font "" where it is body text's. */
function cellFace(face: Face | null, body: Face | null): CellFace | null {
  if (face === null || body === null) return null;
  const [own, text] = [wordFont(face.font).to, wordFont(body.font).to];
  const font = own === text ? "" : own;
  return font === "" && Math.abs(face.size - body.size) < 0.5 ? null : { font, size: face.size };
}

/** The white between the columns of each of a section's stretches, which leaves each column the PDF's width. */
function gapsOf({ setup, width, flows }: Section): (number | null)[] {
  const across = width - setup.margins.left - setup.margins.right;
  return flows.map((c) => (c === null ? null : Math.max(0, (across - c.count * (c.width + 0.5)) / (c.count - 1))));
}

/** The lists with where the text of their first item's page starts. */
function listsPlaced(lists: readonly WordList[], blocks: readonly WordBlock[], sections: readonly Section[]): Finish["lists"] {
  return lists.map((levels, k) => {
    const page = blocks.find((b) => b.k === "item" && b.list === k)?.page;
    const section = sections.find((s) => page !== undefined && s.pages.includes(page)) ?? sections[0];
    return { levels, left: section?.setup.margins.left ?? 72 };
  });
}

/** The running heads and feet the receipt names, each as it stands on each of its pages. */
function namedIn({ out }: Carried, said: readonly string[]): OnPage[] {
  const text = said.join("\n");
  return out.flatMap(({ piece, counts }) => (counts || text.includes(`"${piece.text}"`) ? [piece] : []));
}

/** A PDF's bytes read and made a Word file's text form; a PDF that will not open says why, as ao open does. */
export async function wordFromPdfBytes(
  bytes: Uint8Array,
  engine: PdfEngine,
  entropy: Entropy,
  names: { readonly file: string; readonly source: string },
): Promise<FromPdf> {
  const opened = await openPdf(bytes, engine);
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
    const { engine: lines, aslant } = await upright(opened.engine);
    const { engine: pages, letterless } = await lettered(lines);
    const model = await readPdf({ ...opened, engine: pages }, { anchors: mintPdfAnchors(entropy), form: readForm });
    const tree = readStructTree(opened.doc);
    const chars: (readonly EngineChar[])[] = [];
    if (tree !== null) for (let k = 0; k < pages.pageCount; k++) chars.push(await pages.chars(k));
    const words = await printedWords(pages, model);
    return wordFromPdf(model, names, widthsIn(opened.doc, model), words, { aslant, letterless }, (m) => taggedTables(m, tree, chars));
  } finally {
    opened.engine.close();
  }
}
export { readText } from "./direction.ts";
