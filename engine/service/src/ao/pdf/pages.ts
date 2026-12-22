// page-order.md: a PDF's pages in order, one a line, each with its size, where it came from when a page list brought
// it in while the folder lives, and ao's finding: how many words it has and its first ones, or for a page with no
// words what its drawing holds, then its form fields, signature fields, notes and stamps. `blank` is said only of a
// page with none of these and no ink when the engine draws it; a scan or a drawing with no words is never blank: one
// with little ink is looked at closer (marks-look.ts), and says writing, specks, or that it may hold writing. The
// lines' forms are read back by page-lines.ts.
import type { FieldLine, NoteLine, PdfProjection } from "@agentic-office/contracts";
import { decodePng } from "../../core/pdf/projection/index.ts";
import { fieldEntry } from "./fields.ts";
import { lookAt, type Look } from "./marks-look.ts";

/**
 * Where a page came from when the folder's page list brought it in: the file's name and the page's number there, or
 * for a drawn file what the page holds of it ("slides 4-6").
 */
export interface Brought {
  readonly file: string;
  readonly page: number;
  readonly what?: string | undefined;
}

/** One page as page-order.md lays it out. */
export interface PageEntry {
  readonly anchor: string;
  readonly page: number;
  readonly from: Brought | null;
  /** The finding the line ends with: "blank", "212 words: ...". */
  readonly found: string;
}

/** A pixel this dark or darker is ink; paper, its grain and a scan's grey are lighter. */
const INK = 160;
/** Ink on less of the page than this, with no words, is almost no ink. */
const LITTLE = 0.001;
/** A page of a few lines has ink on less than this: what its marks are is worth a closer look. */
const FEW = 0.02;

/** What a wordless page's drawings hold: the share of it that is ink, and what its marks are where they were looked at. */
export interface PageInk {
  readonly share: number;
  readonly look: Look | null;
}

/** A wordless page's ink; "left" for one not drawn because lighter ones, stored alike, are full pages. */
export type Ink = PageInk | "left";

/** What a page drawn LOOK_PX on its long side holds; its marks are looked at where `close` says so of its share of ink. */
export function inkIn(png: Uint8Array, close: (share: number) => boolean): PageInk {
  const pixels = decodePng(png);
  const { width, height, rgb } = pixels;
  let ink = 0;
  for (let i = 0; i < width * height; i++) {
    const [r, g, b] = [rgb[i * 3] ?? 255, rgb[i * 3 + 1] ?? 255, rgb[i * 3 + 2] ?? 255];
    if (0.299 * r + 0.587 * g + 0.114 * b < INK) ink++;
  }
  const share = width * height === 0 ? 0 : ink / (width * height);
  return { share, look: close(share) ? lookAt(pixels) : null };
}

/** The words a page's text blocks hold, in reading order; a form's area holds its titles, then its count of fields. */
export const pageWords = (page: PdfProjection["pages"][number]): string[] =>
  page.blocks
    .flatMap((b) => (b.kind === "form_area" ? b.text.split(" · ").slice(0, -1) : [b.text]))
    .flatMap((t) => t.split(/\s+/u))
    .filter((w) => w !== "");

const FIRST = 7;
const percent = (share: number): string =>
  share >= 0.01
    ? `${Math.round(share * 100)}%`
    : share >= 0.0001
      ? `${(share * 100).toFixed(share >= 0.001 ? 1 : 2)}%`
      : "less than 0.01%";

type Page = PdfProjection["pages"][number];

const counted = (n: number, one: string): string => `${n} ${one}${n === 1 ? "" : "s"}`;
/** The first words of a value or a note, in brackets; nothing for none. */
function quote(text: string | null | undefined): string {
  const words = (text ?? "").split(/\s+/u).filter((w) => w !== "");
  if (words.length === 0) return "";
  return ` ("${words.slice(0, FIRST).join(" ")}${words.length > FIRST ? "…" : ""}")`;
}

/** A page's form fields: how many, and how many hold a value or a tick; `quoted`: the first value too. */
function fieldWords(count: number, lines: readonly FieldLine[], quoted: boolean): string[] {
  const signatures = lines.filter((f) => f.kind === "signature");
  const values = lines.flatMap((f) => {
    const e = f.kind === "signature" ? null : fieldEntry(f);
    return e === null || e.value === "" || e.value === "unchecked" ? [] : [e.value];
  });
  const others = count - signatures.length;
  const many = others === 1 ? "filled" : `${values.length} filled`;
  const filled =
    values.length === 0 ? "" : `, ${many}${quoted ? quote(values.find((v) => v !== "checked")) : ""}`;
  return [
    ...(others <= 0 ? [] : [`${counted(others, "form field")}${filled}`]),
    ...signatures.map((f) => `a signature field, ${f.shown}`),
  ];
}

/** What a page holds beside its own print: its fields, its notes and the files on it. `quoted`: their first words too. */
function heldOn(page: Page, x: PdfProjection, quoted: boolean): string[] {
  const lines = (x.form?.sections ?? []).flatMap((s) => s.fields).filter((f) => f.page === page.page);
  const notes = x.notes.filter((n: NoteLine) => n.page === page.page && n.kind !== "link");
  const files = notes.filter((n) => n.kind === "file").length;
  const text = notes.find((n) => n.kind !== "file" && (n.text ?? "").trim() !== "")?.text;
  return [
    ...fieldWords(page.fields, lines, quoted),
    ...(notes.length === files ? [] : [`${counted(notes.length - files, "note")}${quoted ? quote(text) : ""}`]),
    ...(files === 0 ? [] : [counted(files, "attached file")]),
  ];
}

const inPart = (from: number, to: number): string => {
  const part = (at: number): number => Math.min(4, Math.floor(at * 5));
  const PLACES = ["at its top", "in its upper part", "at its middle", "in its lower part", "at its foot"];
  return part(from) === part(to) ? ` ${PLACES[part(from)] ?? ""}` : "";
};

/** What the drawing of a page with no words is. */
function drawnWords(page: Page, ink: PageInk): string {
  const what = page.text === "scanned" ? "a scan" : "a picture or drawing";
  const { share, look } = ink;
  if (look?.kind === "writing")
    return `no words ao can read, but writing: ${what}, ${look.lines === 1 ? "one line" : `about ${look.lines} lines`}${inPart(look.from, look.to)}: look at it`;
  if (look?.kind === "unsure") return `no words ao can read: ${what} that may hold writing: look at it`;
  if (share >= LITTLE) return `no words: ${what}, ink on ${percent(share)} of it`;
  if (look === null) return `no words: ${what}, little ink on it, which may be writing: look at it`;
  return look.kind === "none"
    ? `no words, almost no ink: ${what}, nothing dark on it`
    : `no words, almost no ink: ${what}, specks on ${percent(share)} of it`;
}

/** Whether a page's own content draws nothing, by the engine's read; a scan always draws. */
const drawsNothing = (page: Page): boolean => page.blank && page.text !== "scanned";

/** Whether a page with this share of ink is one of text or pictures, not one with a few marks on it. */
export const isFull = (share: number): boolean => share >= FEW;

/** Whether a wordless page's marks are worth a closer look: it has little ink, and nothing else that keeps it. */
export const looksClose = (page: Page, x: PdfProjection, share: number): boolean =>
  !isFull(share) && !(share === 0 && drawsNothing(page)) && heldOn(page, x, false).length === 0;

/** ao's finding on a page: its words, or what its drawing is, `ink` null when it was not drawn; then what it holds. */
export function finding(page: Page, x: PdfProjection, ink: Ink | null): string {
  const words = pageWords(page);
  const held = heldOn(page, x, words.length === 0).map((h) => `, ${h}`).join("");
  if (words.length > 0) {
    const first = words.slice(0, FIRST).join(" ");
    return `${counted(words.length, "word")}${held}: "${first}${words.length > FIRST ? "…" : ""}"`;
  }
  const stamps = (page.stamps ?? []).map((s) => `"${s.text}"`);
  if (drawsNothing(page) && held !== "") return `no printed words${held}`;
  if (drawsNothing(page) && stamps.length > 0) return `nothing but the stamp ${stamps.join(" and ")}`;
  if (ink === null) return `no words; not drawn, so not known to be blank${held}`;
  const what = page.text === "scanned" ? "a scan" : "a picture or drawing";
  if (ink === "left") return `no words: ${what}, not looked at${held}`;
  if (ink.share === 0 && drawsNothing(page)) return "blank";
  // A field's value and a note are in the drawing too, so its marks say nothing of the page itself.
  if (held !== "") return `no words: ${what}, ink on ${percent(ink.share)} of it${held}`;
  return drawnWords(page, ink);
}

const ALPHABET = "0123456789abcdefghjkmnpqrstvwxyz";

/** A line's anchor: six characters drawn from the version and the page, the same at every layout of that version. */
function anchorOf(version: string, page: number, taken: Set<string>): string {
  for (let salt = 0; ; salt++) {
    let h = 0x811c9dc5;
    let g = 0x01000193;
    for (const c of `${version}:${page}:${salt}`) {
      h = Math.imul(h ^ c.charCodeAt(0), 0x01000193) >>> 0;
      g = Math.imul(g ^ c.charCodeAt(0), 0x5bd1e995) >>> 0;
    }
    let a = "";
    for (let k = 0; k < 6; k++) a += ALPHABET[((k < 3 ? h : g) >>> ((k % 3) * 5)) & 31];
    if (!taken.has(a)) {
      taken.add(a);
      return a;
    }
  }
}

const HEAD = [
  "# The pages in order, one a line; a save writes the order the lines give.",
  "# Delete a line: that page is taken out. Move a line: the page moves there.",
  "# End a line `· turn right`, `· turn left` or `· turn over`: the page turns as a reader sees it.",
  '# A new line `all of "other.pdf"`, `pages 2-5 of "other.pdf"` or `page 3 of "other.pdf"` brings those pages in there.',
  '# A picture is a page: `all of "photo.jpg"`.',
  '# A Word file, workbook or deck comes in drawn as pages: `all of "talk.pptx" · 3 slides a page, lines for notes`.',
  '# Its settings after `·`: a deck\'s `slides with notes`, `A4`, `hidden slides too`; a workbook\'s `sheets "A", "B"`, `as set`; `with changes`.',
  "# blank: nothing on it. `look at it`: see the page by ao look before you take it out. A page with words shows how many and its first ones.",
];

/** The head's line for a long scan, some of whose pages are not drawn. */
const LEFT =
  "# not looked at: a page ao did not draw, as pages here stored the same way in fewer bytes are full ones. ao look draws it.";

export const pageLine = (e: PageEntry, size: string): string =>
  `{${e.anchor}} page ${e.page} · ${size}${e.from === null ? "" : ` · from "${e.from.file}" ${e.from.what ?? `page ${e.from.page}`}`} · ${e.found}`;

/**
 * page-order.md for the file as the projection reads it: `ink` what each wordless page's drawing holds (null where
 * the page was not drawn), `from` where a page came from while the folder lives.
 */
export function pageOrderFile(
  x: PdfProjection,
  version: string,
  ink: ReadonlyMap<number, Ink>,
  from: readonly (Brought | null)[],
): { readonly text: string; readonly entries: PageEntry[] } {
  const taken = new Set<string>();
  const entries = x.pages.map((p) => ({
    anchor: anchorOf(version, p.page, taken),
    page: p.page,
    from: from[p.page - 1] ?? null,
    found: finding(p, x, ink.get(p.page) ?? null),
  }));
  const lines = entries.map((e, i) => pageLine(e, x.pages[i]?.size ?? ""));
  const head = [...ink.values()].includes("left") ? [...HEAD, LEFT] : HEAD;
  return { text: `${[...head, ...lines].join("\n")}\n`, entries };
}
