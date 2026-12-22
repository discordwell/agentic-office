// Page lines, their text blocks with anchors, and notes. A block's metadata comes before its text, so a cut line
// keeps it. Covered text stays inside its block, marked.
import type { NoteLine, PageView } from "../pdf/projection.ts";
import type { StampView } from "../pdf/stamp-view.ts";
import { plural } from "./words.ts";

const TEXT_WORDS: Readonly<Record<PageView["text"], string>> = {
  real: "",
  scanned: "scan · one image covers the page",
  ocr_layer: "scan whose only text is an OCR layer, which may be wrong",
  mixed: "text over a scan",
  none: "no text",
};

/**
 * What a page line says when the page's facts count text under a box or image; the words are marked in their block,
 * and the find marks a hit on such a page.
 */
export const COVERED_PAGE =
  "text under a box or image: words printed for this page may be covered on it; do not repeat them";

/** "page 1 · Letter portrait · tagged · 9 fields · 1 note". */
export function pageLine(p: PageView, withFirst: boolean, covered: boolean): string {
  const kind = p.blank ? "blank" : TEXT_WORDS[p.text];
  return [
    `page ${p.page}`,
    ...(p.label === null ? [] : [`label "${p.label}"`]),
    p.size,
    ...(kind === "" ? [] : [kind]),
    ...(p.tagged ? ["tagged"] : []),
    ...(p.fields > 0 ? [plural(p.fields, "field")] : []),
    ...(p.notes > 0 ? [plural(p.notes, "note")] : []),
    ...(p.boxes.length > 0 ? [plural(p.boxes.length, "black box", "black boxes")] : []),
    ...(covered ? [COVERED_PAGE] : []),
    ...(withFirst && p.firstLine !== null ? [`first line "${p.firstLine}"`] : []),
  ].join(" · ");
}

const KIND_WORDS: Readonly<Record<PageView["blocks"][number]["kind"], string>> = {
  heading: "heading",
  paragraph: "paragraph",
  list_item: "list item",
  table: "table",
  caption: "caption",
  header: "header",
  footer: "footer",
  page_number: "page number",
  form_area: "form area",
  other: "other",
};

/** The text with each covered span marked where it stands. */
export function marked(b: PageView["blocks"][number]): string {
  let out = "";
  let at = 0;
  for (const c of [...b.covered].sort((x, y) => x.from - y.from)) {
    out += `${b.text.slice(at, c.from)}[covered on the page: ${b.text.slice(c.from, c.to)}]`;
    at = c.to;
  }
  return out + b.text.slice(at);
}

/** A block as the line of its page's file: a heading after "# ", the words a box covers marked. */
export const fileLine = (b: PageView["blocks"][number]): string =>
  b.kind === "heading" ? `# ${marked(b)}` : marked(b);

/** The words of a line of a page's file that stands for the block, its marks taken off. */
export function wordsOfLine(b: PageView["blocks"][number], line: string): string {
  const text = b.kind === "heading" ? line.replace(/^#\s+/u, "") : line;
  return b.covered.length === 0 ? text : text.replace(/\[covered on the page: ([^\]]*)\]/gu, "$1");
}

/**
 * A line the page's content prints as a pagination artifact, which the page's blocks leave out (core/pdf/stamp): its
 * kind by where it sits, running only where other pages print it too, its place and its words. It has no anchor.
 */
export function stampLine(s: StampView): string {
  const row = s.at.split(" ")[0];
  const kind = row === "top" ? "header" : row === "bottom" ? "footer" : "stamp";
  return [s.running && kind !== "stamp" ? `running ${kind}` : kind, s.at, s.text].join(" · ");
}

export function blockLine(b: PageView["blocks"][number]): string {
  const tag = b.kind === "heading" && b.tag !== null && /^H[1-6]$/u.test(b.tag) ? ` ${b.tag}` : "";
  const table = b.table === null ? [] : [`${b.table.rows} rows × ${b.table.columns} columns`];
  return [`{${b.anchor}} ${KIND_WORDS[b.kind]}${tag}`, b.place, ...table, marked(b)].join(" · ");
}

function noteBody(n: NoteLine): string {
  const by = n.author === null ? "by no named author" : `by "${n.author}"`;
  return [
    `${by}${n.date === null ? "" : `, ${n.date}`}`,
    ...(n.replyTo === null ? [] : [`a reply to {${n.replyTo}}`]),
    ...(n.field === null ? [] : [`on field {${n.field.anchor}} ${n.field.name}`]),
    ...(n.on === null || n.field !== null ? [] : [`on "${n.on}"`]),
    ...(n.text === null ? [] : [`"${n.text}"`]),
  ].join(" · ");
}

const NOTE_KIND: Readonly<Record<NoteLine["kind"], string>> = {
  note: "note",
  free_text: "printed note",
  highlight: "highlight",
  underline: "underline",
  strikeout: "strikeout",
  squiggly: "squiggly underline",
  // A viewer's loose mark lies over the page: anyone can move or delete it.
  ink: "loose drawing",
  shape: "loose shape",
  stamp: "loose stamp",
  file: "attached file",
  link: "link",
  redact: "redaction mark",
  caret: "caret",
  other: "markup",
};

/** A note in a read's NOTES: "{a9e4rx} page 1 · note by "Clerk", 2026-09-30 · on "FY2027" · "...". */
export const noteLine = (n: NoteLine): string =>
  `{${n.anchor}} page ${n.page} · ${NOTE_KIND[n.kind]} ${noteBody(n)}`;

/** A note under its page in a pages read: "note {b6c9qs} by "Legal" · on... ·...". */
export const pageNoteLine = (n: NoteLine): string =>
  `${NOTE_KIND[n.kind]} {${n.anchor}} ${noteBody(n)}`;
