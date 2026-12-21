// A PDF's pages as units for a Word file, in the reader's reading order (core/pdf/read): headings, runs of text, list
// items and tables, with what stays out of the body. Running heads and page numbers stay out; a bullet the PDF draws
// apart from its words, as Word's "o" in another font, is paired with the line on its baseline, so each item is one
// unit whatever block the reader put its lines in.
import type { PageModel, PdfModel, TextBlock, TextLine } from "../../core/pdf/read/index.ts";
import { LIST_MARKER } from "../../core/pdf/read/kinds.ts";
import { displaySize } from "../../core/pdf/read/pages.ts";
import type { ListKind } from "./types.ts";

/** An item's marker: the words it prints, where it starts, its kind, and how much of its line's text it takes. */
export interface Marker {
  readonly text: string;
  readonly x0: number;
  readonly kind: ListKind;
  readonly cut: number;
}

export interface Unit {
  readonly k: "heading" | "text" | "item" | "table";
  /** From 1. */
  readonly page: number;
  readonly lines: readonly TextLine[];
  readonly marker: Marker | null;
  /** The structure element's type where the file is tagged: "H1", "P", "LI". */
  readonly tag: string | null;
}

/** Signs a list's bullet is drawn with; "o" and "§" only drawn apart, as Word's second and third bullets are. */
const BULLET = /^[•◦▪▫‣⁃●○■□►▸➢➤✓✔∙·\-–—*\uF000-\uF0FF]$/u;
const APART = /^[o§]$/u;
/** A number, a letter or a roman numeral with "." or ")" or in parentheses: an item's number alone on its line. */
const NUMBER_ONLY = /^(?:\(?(?:\d{1,3}|[a-zA-Z]|[ivxlcIVXLC]{1,5})[.)]|\((?:\d{1,3}|[a-zA-Z]|[ivxlcIVXLC]{1,5})\))$/u;

const kindOf = (marker: string): ListKind =>
  BULLET.test(marker) || APART.test(marker) ? "bullet" : "number";

/** A line that is only an item's marker, drawn apart from its words. */
function markerOnly(line: TextLine): boolean {
  const t = line.text.trim();
  return BULLET.test(t) || APART.test(t) || NUMBER_ONLY.test(t);
}

/** Each text line by the marker-only line on its baseline just left of it. */
function pairs(lines: readonly TextLine[]): Map<TextLine, TextLine> {
  const out = new Map<TextLine, TextLine>();
  for (const m of lines.filter(markerOnly)) {
    const size = m.spans[0]?.size ?? 10;
    let best: TextLine | null = null;
    for (const t of lines) {
      if (markerOnly(t) || out.has(t) || Math.abs(t.base - m.base) > 0.4 * size) continue;
      const gap = t.rect.x0 - m.rect.x1;
      if (gap < -1 || gap > 6 * size) continue;
      if (best === null || t.rect.x0 < best.rect.x0) best = t;
    }
    if (best !== null) out.set(best, m);
  }
  return out;
}

/** The marker a line starts with, when it is drawn in the line: "1.", "•", or a lone "o" in a font of its own. */
function inlineMarker(line: TextLine): Marker | null {
  const text = line.text;
  const m = LIST_MARKER.exec(`${text} `);
  const [first, second] = line.spans;
  const apart =
    first !== undefined &&
    second !== undefined &&
    APART.test(first.text.trim()) &&
    first.font !== second.font;
  const mark = m?.[0].trim() ?? (apart ? (first?.text.trim() ?? "") : null);
  if (mark === null || mark === "") return null;
  const lead = text.length - text.trimStart().length;
  const after = text.slice(lead + mark.length);
  return {
    text: mark,
    x0: line.rect.x0,
    kind: kindOf(mark),
    cut: lead + mark.length + (after.length - after.trimStart().length),
  };
}

/** The blocks that are no part of the body: running heads and page numbers, the reader's and those `running` adds. */
const outOfBody = (b: TextBlock, running: ReadonlySet<TextBlock>): boolean =>
  b.kind === "header" ||
  b.kind === "footer" ||
  b.kind === "page_number" ||
  b.kind === "form_area" ||
  running.has(b);

/** A page's units in reading order; a scanned page has none. */
export function pageUnits(page: PageModel, n: number, running: ReadonlySet<TextBlock>): Unit[] {
  const blocks = page.blocks.filter((b) => !outOfBody(b, running));
  const lineOf = (i: number): TextLine | undefined => page.lines[i];
  const all = blocks.flatMap((b) => b.lines.flatMap((i) => lineOf(i) ?? []));
  const paired = pairs(all);
  const used = new Set(paired.values());
  const units: Unit[] = [];
  for (const b of blocks) {
    const lines = b.lines.flatMap((i) => lineOf(i) ?? []).filter((l) => !used.has(l));
    if (lines.length === 0) continue;
    if (b.kind === "heading" || b.kind === "table") {
      units.push({ k: b.kind, page: n, lines, marker: null, tag: b.tag });
      continue;
    }
    units.push(...itemsOf(lines, paired, b, n));
  }
  return units;
}

/** A block's lines cut where an item's marker starts one: a block the reader made of several items gives each. A
 * marker counts on a block's first line, in a list item's block, and after an item, never inside a run of text. */
function itemsOf(
  lines: readonly TextLine[],
  paired: ReadonlyMap<TextLine, TextLine>,
  b: TextBlock,
  n: number,
): Unit[] {
  const out: { k: Unit["k"]; lines: TextLine[]; marker: Marker | null }[] = [];
  lines.forEach((line, j) => {
    const m = paired.get(line);
    const cur = out.at(-1);
    const marker: Marker | null =
      m !== undefined
        ? { text: m.text.trim(), x0: m.rect.x0, kind: kindOf(m.text.trim()), cut: 0 }
        : j === 0 || b.kind === "list_item" || cur?.k === "item"
          ? inlineMarker(line)
          : null;
    if (marker !== null || cur === undefined)
      out.push({ k: marker === null ? "text" : "item", lines: [line], marker });
    else cur.lines.push(line);
  });
  return out.map((u) => ({ ...u, page: n, tag: b.tag }));
}

/** A block's words with its digits as #, so "Page 1 of 2" and "Page 2 of 2" read as one. */
const wordsOf = (b: TextBlock): string => b.text.toLowerCase().replace(/\d+/gu, "#").trim();

/**
 * Blocks in the top or bottom tenth of the page whose words, digits aside, stand at one height on two pages or more:
 * a running head or foot of a file too short for the reader's own test (core/pdf/read/repeats.ts asks three pages).
 */
export function runningBlocks(model: PdfModel): Set<TextBlock> {
  const band = (p: PageModel, b: TextBlock): boolean => {
    const { h } = displaySize(p);
    return b.rect.bottom <= 0.1 * h || b.rect.top >= 0.9 * h;
  };
  const seen = new Map<string, { page: number; block: TextBlock }[]>();
  model.pages.forEach((p, k) => {
    for (const b of p.blocks) {
      if (!band(p, b) || b.kind === "table") continue;
      const key = `${wordsOf(b)}|${Math.round(b.rect.top / 3)}`;
      seen.set(key, [...(seen.get(key) ?? []), { page: k, block: b }]);
    }
  });
  const out = new Set<TextBlock>();
  for (const hits of seen.values())
    if (new Set(hits.map((h) => h.page)).size >= 2) for (const h of hits) out.add(h.block);
  return out;
}

/** A unit's words, its lines' text split at spaces. */
const unitWords = (u: Unit): string[] => u.lines.flatMap((l) => l.text.split(/\s+/u)).filter((w) => w !== "");

/** A table unit's first line of words: those on its top baseline, left to right. */
function headWords(u: Unit): string[] {
  const top = Math.min(...u.lines.map((l) => l.base));
  const first = u.lines.filter((l) => l.base - top <= 2).sort((a, b) => a.rect.x0 - b.rect.x0);
  return first.flatMap((l) => l.text.split(/\s+/u)).filter((w) => w !== "");
}

/**
 * The units without the head row a table repeats where it goes on over a page end, when the PDF sets it apart from
 * the table (a tagged file marks it as a page's artifact): the lines on the next page, above the table that goes on
 * there and nothing else between, whose words are the table's first line's.
 */
export function withoutRepeatedHeads(units: readonly Unit[]): Unit[] {
  const out: Unit[] = [];
  for (let k = 0; k < units.length; k++) {
    const u = units[k] as Unit;
    out.push(u);
    if (u.k !== "table") continue;
    let j = k + 1;
    while (units[j] !== undefined && units[j]?.k !== "table" && units[j]?.page === u.page + 1) j++;
    const next = units[j];
    if (j === k + 1 || next === undefined || next.k !== "table" || next.page !== u.page + 1) continue;
    const between = units.slice(k + 1, j);
    const top = Math.min(...next.lines.map((l) => l.rect.top));
    const above = between.every((b) => b.lines.every((l) => l.rect.bottom <= top + 1));
    if (above && between.flatMap(unitWords).join(" ") === headWords(u).join(" ")) k = j - 1;
  }
  return out;
}
