// The receipt of a Word file made from a PDF, in a reader's words: what it holds, then, each only when true, what it
// does not carry as the PDF has it, by page, so nothing is missing without a word.
import type { HeadsSaid } from "./carried.ts";
import type { LostWord, OnPage } from "./count.ts";
import { setupWords } from "./folder.ts";
import type { Section } from "./sections.ts";
import type { FontSwap, FormSaid, NotCarried, UnseenText, WordBlock } from "./types.ts";

const plural = (n: number, one: string, many = `${one}s`): string =>
  `${n === 0 ? "no" : n} ${n === 1 ? one : many}`;

/** "Page 3", "Pages 3 and 5": a sentence's first words. */
const pagesFirst = (pages: readonly number[]): string => {
  const w = pagesWords(pages);
  return w.charAt(0).toUpperCase() + w.slice(1);
};

/** "a", "a and b", "a, b and c". */
const listed = (items: readonly (string | number)[]): string =>
  items.length < 2 ? items.join("") : `${items.slice(0, -1).join(", ")} and ${items.at(-1)}`;

/** "page 3", "pages 3 and 5", "pages 2, 4 and 6". */
export function pagesWords(pages: readonly number[]): string {
  const p = [...new Set(pages)].sort((a, b) => a - b);
  return `${p.length === 1 ? "page" : "pages"} ${listed(p)}`;
}

const UNSEEN: Readonly<Record<UnseenText["fact"], string>> = {
  covered_text: "text under a box drawn over it",
  white_text: "white text",
  invisible_text: "invisible text",
  text_outside_crop: "text outside the page's edges",
  layer_off: "text on a layer that is switched off",
};

/** The text the PDF does not show, by kind, its pages and how many characters: none of it is in the Word file. */
function unseenSaid(unseen: readonly UnseenText[]): string[] {
  const kinds = (Object.keys(UNSEEN) as UnseenText["fact"][]).flatMap((fact) => {
    const of = unseen.filter((u) => u.fact === fact);
    const chars = of.reduce((n, u) => n + u.chars, 0);
    return of.length === 0 ? [] : [`${UNSEEN[fact]} on ${pagesWords(of.map((u) => u.page))} (${plural(chars, "character")})`];
  });
  return kinds.length === 0 ? [] : [`Left out, as the PDF does not show it: ${listed(kinds)}.`];
}

/** The lists among the blocks: those with an item of the first level, one that goes on after a paragraph counted once. */
const listCount = (blocks: readonly WordBlock[]): number =>
  new Set(blocks.flatMap((b) => (b.k === "item" && b.level === 0 ? [b.list] : []))).size;

const fontSaid = (s: FontSwap): string =>
  s.sameWidths
    ? `${s.from}, a font of the PDF, is set as ${s.to}, which has its widths.`
    : `${s.from}, a font of the PDF, is not one Word has: it is set as ${s.to}, the nearest ao knows, so lines may end elsewhere.`;

/**
 * The sections' page set-ups: the first section's, then each other set-up with its pages, "Letter portrait, margins
 * 72 pt; pages 7 and 8 Letter landscape, margins 72 pt, a section of their own".
 */
function setupSaid(sections: readonly [Section, ...Section[]]): string {
  const words = (s: Section): string => setupWords(s.setup).replace(" · ", ", ");
  const main = words(sections[0]);
  const others = new Map<string, number[]>();
  for (const s of sections) if (words(s) !== main) others.set(words(s), [...(others.get(words(s)) ?? []), ...s.pages]);
  const rest = [...others].map(([w, pages]) => `; ${pagesWords(pages)} ${w}, ${pages.length === 1 ? "a section of its own" : "a section of their own"}`);
  return `${main}${rest.join("")}`;
}

/** The PDF's notes and attachments, which the Word file has none of. */
function besideSaid(notes: readonly number[], attachments: readonly string[]): string[] {
  const named = attachments.map((a) => `"${a}"`);
  const parts = [
    ...(notes.length === 0 ? [] : [`the PDF's ${notes.length === 1 ? "note" : `${notes.length} notes`} (${pagesWords(notes)})`]),
    ...(named.length === 0 ? [] : [`its ${named.length === 1 ? "attachment" : "attachments"} ${listed(named)}`]),
  ];
  return parts.length === 0 ? [] : [`Not in the Word file: ${listed(parts)}.`];
}

/** A sentence about some pages, in its words for one page or for more; none where there are no pages. */
const aboutPages = (pages: readonly number[], one: string, many: string): string[] =>
  pages.length === 0 ? [] : [`${pagesFirst(pages)} ${pages.length === 1 ? one : many}`];

/** What the Word file's headers and footers hold of the PDF's running heads and feet. */
function headsSaid(h: HeadsSaid | null): string[] {
  if (h === null) return [];
  const numbers = h.numbers.length === 0 ? [] : [`page numbers, fields Word counts (${h.numbers.map((n) => `"${n}"`).join(", ")})`];
  const what = listed([...h.words.map((w) => `"${w}"`), ...numbers]);
  const sides = [
    h.own > 1 ? `${h.own} sections have their own` : "",
    h.even ? "even pages have their own" : "",
    h.first === null ? "" : `the first page has ${h.first === "none" ? "none" : "its own"}`,
  ].filter((x) => x !== "");
  const typed = h.typed.length === 0 ? [] : [`The count ${listed(h.typed.map((t) => `"${t}"`))} beside the page number is typed: it is not the number of pages the PDF has.`];
  return [
    `The running heads and feet are the Word file's header and footer, once each: ${what}${sides.length === 0 ? "" : `; ${listed(sides)}`}.`,
    ...aboutPages(h.added, "lacks some of them in the PDF, and the Word file has them there too.", "lack some of them in the PDF, and the Word file has them there too."),
    ...typed,
  ];
}

/** The running heads and feet and the page numbers left out of the body and in no header or footer. */
function runningSaid(not: NotCarried): string[] {
  if (not.running.length === 0 && not.numbered.length === 0) return [];
  const heads = not.running.map((r) => `"${r}"`).join(", ");
  const form = not.numberedAs === null ? "" : `"${not.numberedAs}", `;
  const numbers = not.numbered.length > 0 ? `page numbers (${form}${pagesWords(not.numbered)})` : "";
  const what = [heads === "" ? "" : `running heads and feet ${heads}`, numbers].filter((w) => w !== "");
  return [
    `Left out of the body: ${what.join(", and ")}; the Word file has no header or footer for them (header-footer.md makes one).`,
  ];
}

/** Words set aslant over the pages, each once with its pages. */
function aslantSaid(aslant: NotCarried["aslant"]): string[] {
  const by = new Map<string, number[]>();
  for (const a of aslant) by.set(a.text, [...(by.get(a.text) ?? []), a.page]);
  if (by.size === 0) return [];
  const each = [...by].map(([text, pages]) => `"${text}" (${pagesWords(pages)})`);
  return [`Left out, words set aslant over the page as a watermark is: ${listed(each)}; Word's Design tab, Watermark, sets one.`];
}

/** At most this many places of signs with no letter are named one by one. */
const PLACES = 8;

/** The signs left out for want of a letter, each by the words it follows. */
function letterlessSaid(places: NotCarried["letterless"]): string[] {
  if (places.length === 0) return [];
  const shown = places.slice(0, PLACES).map((p) => (p.text === "" ? `before any word of page ${p.page}` : `after "${p.text}" (page ${p.page})`));
  const more = places.length - shown.length;
  const rest = more === 0 ? "" : `, and ${plural(more, "place")} more on ${pagesWords(places.slice(PLACES).map((p) => p.page))}`;
  return [
    `Left out, signs the PDF draws and gives no letter for, as the pieces of a formula's tall bracket: ${listed(shown)}${rest}. Write there what the page shows.`,
  ];
}

/** A form's values and boxes, words in the Word file, and its fields that hold nothing or are not shown. */
function formSaid(form: FormSaid | null): string[] {
  if (form === null) return [];
  const { values, boxes, empty, unplaced } = form;
  const ticks = `${plural(boxes, "box", "boxes")} to tick (\u2612 ticked, \u2610 not)`;
  const held = [...(values === 0 ? [] : [plural(values, "value")]), ...(boxes === 0 ? [] : [ticks])];
  const one = values + boxes === 1;
  const inIt = held.length === 0 ? "" : `: ${listed(held)} ${one ? "is" : "are"} words in it, ${one ? "" : "each "}where its field stood`;
  const none = empty.length === 0 ? "" : ` ${plural(empty.length, "field")} with no value: ${listed(empty.map((n) => `"${n}"`))}.`;
  const hidden = unplaced.map((u) => `"${u.name}" on page ${u.page} (${u.value})`);
  return [
    `A Word file takes no form fields from a PDF${inIt}.${none}`,
    ...(hidden.length === 0 ? [] : [`Values of the form its pages do not show as words, not in the Word file: ${hidden.join(", ")}.`]),
  ];
}

/** At most this many lost words are named one by one. */
const NAMED = 60;

/** The text boxes typed on the pages: how many are words of the file, and the words of each that is not. */
function typedSaid({ words, unplaced }: NotCarried["typed"]): string[] {
  const one = words.length === 1;
  return [
    ...(words.length === 0
      ? []
      : [`${one ? "The text box" : `The ${words.length} text boxes`} typed on ${pagesWords(words.map((w) => w.page))} ${one ? "is" : "are"} words of the Word file, where ${one ? "it" : "each"} stood.`]),
    ...(unplaced.length === 0
      ? []
      : [`Not in the Word file: words typed on the PDF's pages as text boxes, on ${placesSaid(unplaced)}. Put them in where they belong.`]),
  ];
}

/** Words a line's end parts whose hyphen the PDF does not settle. */
function hyphenedSaid(words: NotCarried["hyphened"]): string[] {
  if (words.length === 0) return [];
  const one = words.length === 1;
  return [
    `${plural(words.length, "word")} that a line's end parts in the PDF ${one ? "stands" : "stand"} nowhere else in it to show whether the hyphen there is the word's own. The Word file has ${one ? "it" : "them"} so, by ao's judgement, for you to check: ${placesSaid(words)}.`,
  ];
}

/** Words by page, each quoted, and where the ones past NAMED stand. */
export function placesSaid(words: readonly OnPage[]): string {
  const shown = words.slice(0, NAMED);
  const pages = [...new Set(shown.map((l) => l.page))].map(
    (page) => `page ${page} ${listed(shown.filter((l) => l.page === page).map((l) => `"${l.text}"`))}`,
  );
  const more = words.length - shown.length;
  return pages.join("; ") + (more === 0 ? "" : `; and ${more} more on ${pagesWords(words.slice(NAMED).map((l) => l.page))}`);
}

/** The PDF's words that neither the Word file nor the receipt has, and those blanks part there, by page; none where there are none. */
export function lostSaid(words: readonly LostWord[]): string[] {
  const lost = words.filter((w) => w.parted === undefined);
  const parted = words.flatMap((w) => (w.parted === undefined ? [] : [{ page: w.page, text: w.parted }]));
  const [one, single] = [lost.length === 1, parted.length === 1];
  return [
    ...(lost.length === 0
      ? []
      : [
          `Lost: ${plural(lost.length, "word")} of the PDF ${one ? "is" : "are"} not in the Word file, and ao left ${one ? "it" : "them"} out by a fault of its own: ${placesSaid(lost)}. Read ${one ? "that place" : "those places"} in the PDF and put the words in.`,
        ]),
    ...(parted.length === 0
      ? []
      : [
          `Parted by blanks: ${plural(parted.length, "word")} of the PDF ${single ? "stands" : "stand"} in pieces in the Word file, by a fault of ao's own: ${placesSaid(parted)}. Take the blanks out of ${single ? "it" : "each"}.`,
        ]),
  ];
}

/** What a person does for the words of a PDF that is a scan. */
export const OCR_FIRST = "To have its words, run a text recognition (OCR) tool over the PDF first, then ao new --from the PDF it gives.";

/** Pages that are pictures: scans, where each stood and what to do for its words, scans with words over them, drawings. */
function picturesSaid(not: NotCarried): string[] {
  const ocr = "reading them needs OCR, which ao does not do.";
  const one = not.scans.length === 1;
  const stood = not.stood.map((s) => `${one ? "It" : not.stood.length === 1 ? "They" : pagesWords(s.pages)} stood ${s.side} "${s.words}"`);
  const places = stood.length === 0 ? "" : `${stood.map((s, k) => (k === 0 ? s.charAt(0).toUpperCase() + s.slice(1) : s)).join(", ")}. `;
  const pictures = aboutPages(
    not.scans,
    `is a picture of a page (a scan): none of its words are in the Word file, and the page is not in it as a picture either; ${ocr}`,
    `are pictures of pages (scans): none of their words are in the Word file, and the pages are not in it as pictures either; ${ocr}`,
  );
  return [
    ...pictures.map((p) => `${p} ${places}To have ${one ? "its" : "their"} words, run a text recognition (OCR) tool over the PDF first, then ao new --from the PDF it gives, or type them in there.`),
    ...aboutPages(
      not.written,
      "is a picture with a few words set over it: the Word file has those words only, not the picture nor any words in it, which need OCR.",
      "are pictures with a few words set over them: the Word file has those words only, not the pictures nor any words in them, which need OCR.",
    ),
    ...aboutPages(
      not.drawn,
      "has drawings and no text: nothing of it is in the Word file, and any words in the drawings need OCR.",
      "have drawings and no text: nothing of them is in the Word file, and any words in the drawings need OCR.",
    ),
  ];
}

const NUMBER = ["", "one", "two", "three"];

/** The text the Word file sets in columns, as the PDF does: the pages of each number of them. */
function columnsSaid(blocks: readonly WordBlock[]): string[] {
  const pages = new Map<number, number[]>();
  for (const b of blocks) if (b.columns !== undefined) pages.set(b.columns.count, [...(pages.get(b.columns.count) ?? []), b.page]);
  const each = [...pages].sort((a, b) => a[0] - b[0]).map(([n, on]) => `in ${NUMBER[n] ?? n} columns on ${pagesWords(on)}`);
  return each.length === 0 ? [] : [`Its text is set ${listed(each)}, as in the PDF: a section of the Word file for each run of it, whose words flow from column to column.`];
}

/** Most cells of tables the receipt names; the rest are counted. */
const MOST = 8;

/** The cells of tables that were not read with confidence, a line each. */
function unsureSaid(unsure: NotCarried["unsure"]): string[] {
  if (unsure.length === 0) return [];
  const named = unsure.slice(0, MOST).map((u) => `  the table on page ${u.page}, row ${u.row}: ${u.why}`);
  const more = unsure.length > MOST ? [`  ${unsure.length - MOST} more cells of these kinds`] : [];
  return [`Not sure of ${plural(unsure.length, "cell")} of its tables, so look at ${unsure.length === 1 ? "it" : "them"} beside the PDF:`, ...named, ...more];
}

/** The receipt's lines. */
export function saidOf(
  names: { readonly file: string; readonly source: string; readonly pages: number },
  blocks: readonly WordBlock[],
  sections: readonly [Section, ...Section[]],
  body: string | null,
  heads: HeadsSaid | null,
  not: NotCarried,
): string[] {
  const count = (k: WordBlock["k"]): number => blocks.filter((b) => b.k === k).length;
  const title = count("title") === 0 ? "" : count("subtitle") > 0 ? "a title and subtitle, " : "a title, ";
  return [
    `${names.file}: made from ${names.source} (${plural(names.pages, "page")}): ${title}${plural(count("heading"), "heading")}, ${plural(count("paragraph"), "paragraph")}, ${plural(listCount(blocks), "list")}${count("table") === 0 ? "" : `, ${plural(count("table"), "table")}`}.`,
    `Its page set-up is the PDF's: ${setupSaid(sections)}${body === null ? "" : `; body text ${body}`}.`,
    ...picturesSaid(not),
    ...aboutPages(not.blank, "is blank: the Word file has no page for it.", "are blank: the Word file has no pages for them."),
    ...aboutPages(
      not.layered,
      "is a scan with a text layer under it: the Word file has the layer's words as the PDF holds them, which ao did not read from the picture and cannot check; the scan itself is not in it.",
      "are scans with a text layer under them: the Word file has the layers' words as the PDF holds them, which ao did not read from the pictures and cannot check; the scans themselves are not in it.",
    ),
    ...not.tables.map(
      (t) =>
        `The table on page ${t.page} (${plural(t.rows, "row")}) is not a table in the Word file: its words do not line up into columns ao can read with confidence, so it is written as paragraphs, a row a paragraph, its cells apart by tabs.`,
    ),
    ...unsureSaid(not.unsure),
    ...columnsSaid(blocks),
    ...aboutPages(
      not.columns,
      "is set in columns: read down each column and laid as one.",
      "are set in columns: read down each column and laid as one.",
    ),
    ...formSaid(not.form),
    ...typedSaid(not.typed),
    ...headsSaid(heads),
    ...runningSaid(not),
    ...aslantSaid(not.aslant),
    ...letterlessSaid(not.letterless),
    ...hyphenedSaid(not.hyphened),
    ...unseenSaid(not.unseen),
    ...besideSaid(not.notes, not.attachments),
    ...(not.pictures.length === 0 ? [] : [`The pictures on ${pagesWords(not.pictures)} are not in the Word file.`]),
    ...not.fonts.map(fontSaid),
  ];
}
