// What ao look says of each page of a Word file, so a model can tell whether a block fits without reading spacing from
// the file's XML. A page's words leave out the lines that repeat on most pages, its header and footer; it names
// the anchors of the folder's lines that open and close it, and says when a save changed it since the last look.
import { existsSync, readdirSync, readFileSync } from "node:fs";
import { join } from "node:path";
import { z } from "zod";
import { readJson, writeAtomic } from "@agentic-office/host/state";
import { NOTE_WORDS } from "@agentic-office/service/folder";

export interface PageText {
  readonly page: number;
  readonly lines: readonly string[];
}

const norm = (s: string): string =>
  s
    .toLowerCase()
    .replace(/[^\p{L}\p{N}]+/gu, " ")
    .trim();
/** A roman numeral, as a front matter's header or footer numbers its pages. */
const ROMAN = /^m{0,4}(?:cm|cd|d?c{0,3})(?:xc|xl|l?x{0,3})(?:ix|iv|v?i{0,3})$/u;
/** A line with its numbers, roman ones too, made one sign, as a header's page number differs from page to page. */
const shape = (s: string): string =>
  norm(s)
    .split(" ")
    .map((w) => (w !== "" && ROMAN.test(w) ? "#" : w.replace(/\p{N}+/gu, "#")))
    .join(" ");

/** Each page's lines less those that repeat on at least half the pages, two at least. */
export function bodyLinesOf(pages: readonly PageText[]): string[][] {
  const seen = new Map<string, number>();
  for (const p of pages)
    for (const k of new Set(p.lines.map(shape))) seen.set(k, (seen.get(k) ?? 0) + 1);
  const often = Math.max(2, Math.ceil(pages.length / 2));
  return pages.map((p) =>
    p.lines.filter(
      (l) => norm(l) !== "" && (pages.length < 2 || (seen.get(shape(l)) ?? 0) < often),
    ),
  );
}

/** A folder body line: its anchor and words, and for a table's row, its table and whether its first row repeats. */
export interface BodyLine {
  readonly anchor: string;
  readonly words: string;
  readonly row?: { readonly table: string; readonly repeats: boolean };
  /** A # heading line. */
  readonly heading?: true;
  /** A list item's line. */
  readonly item?: true;
}

/** A ⟦table⟧ line's table, and whether its first row repeats on each page; null for any other line. */
function tableOf(anchor: string, rest: string): { table: string; repeats: boolean } | null {
  const head = /^⟦table · [^⟧]*⟧/u.exec(rest)?.[0];
  return head === undefined ? null : { table: anchor, repeats: head.includes(" · header row · ") };
}

/** The folder's body lines, in order; none when the file has no folder. A {anchor}+ line goes on its line's row. */
export function folderLines(folder: string): BodyLine[] {
  const one = join(folder, "body.md");
  const dir = join(folder, "body");
  const files = existsSync(one)
    ? [one]
    : existsSync(dir)
      ? readdirSync(dir)
          .filter((f) => f.endsWith(".md"))
          .sort()
          .map((f) => join(dir, f))
      : [];
  return bodyLinesIn(files.map((f) => readFileSync(f, "utf8")));
}

/** The body lines of the folder's body files' texts, in their order. */
export function bodyLinesIn(texts: readonly string[]): BodyLine[] {
  const out: BodyLine[] = [];
  let table: { table: string; repeats: boolean } | null = null;
  for (const text of texts)
    for (const l of text.split("\n")) {
      const m = /^\{([0-9a-z]{6})\} ?(.*)$/u.exec(l);
      if (m === null) continue;
      const anchor = m[1] ?? "";
      const raw = m[2] ?? "";
      const rest = raw.replace(/^\[[^\]]*\] /u, "");
      const goesOn = raw.startsWith("+") && out.at(-1)?.anchor === anchor;
      if (!goesOn) table = tableOf(anchor, rest) ?? (rest.startsWith("|") ? table : null);
      const row =
        table !== null && table.table !== anchor && (goesOn || rest.startsWith("|")) ? table : null;
      const words = norm(rest.replace(/\]\{[^}]*\}/gu, ""));
      const heading = !goesOn && /^#{1,9} /u.test(rest) ? { heading: true as const } : {};
      const item = !goesOn && /^ *- /u.test(rest) ? { item: true as const } : {};
      out.push({ anchor, words, ...(row === null ? {} : { row }), ...heading, ...item });
    }
  return out;
}

/** A page number as a drawn line ends with one, its words made plain: digits, roman numerals or a letter. */
const PAGE_NUMBER = /^(?:\d+|[ivxlcdm]+|[a-z])$/u;

/** The words of a table of contents' entry line, ⟦field TOC: "Summary⇥2"⟧, before its own. */
const ENTRY_LINE = "field toc ";

/**
 * Each page's lines less those that read as a heading line's words and a page number and match no entry line of the
 * folder: a table of contents' entries where the folder shows the table as one line (a content control), which
 * would match their heading's line instead.
 */
export function withoutEntries(pages: readonly PageText[], lines: readonly BodyLine[]): PageText[] {
  const headings = new Set(lines.flatMap((l) => (l.heading === true ? [l.words] : [])));
  const shown = new Set(
    lines.flatMap((l) =>
      l.words.startsWith(ENTRY_LINE) ? [l.words.slice(ENTRY_LINE.length)] : [],
    ),
  );
  const entry = (line: string): boolean => {
    const words = norm(line);
    const cut = words.lastIndexOf(" ");
    return (
      cut > 0 &&
      PAGE_NUMBER.test(words.slice(cut + 1)) &&
      headings.has(words.slice(0, cut)) &&
      !shown.has(words)
    );
  };
  return pages.map((p) => ({ page: p.page, lines: p.lines.filter((l) => !entry(l)) }));
}

const TextsSchema = z.strictObject({ texts: z.array(z.string()) });

/**
 * Which pages' words differ from those the last look of the file drew, kept in the state folder; none on a first look
 * or a look of some pages only.
 */
export function changedPages(
  state: string,
  body: readonly (readonly string[])[],
  whole: boolean,
): boolean[] {
  const texts = body.map((ls) => norm(ls.join(" ")));
  if (!whole || !existsSync(state)) return texts.map(() => false);
  const kept = join(state, "look-pages.json");
  const before = readJson(kept, TextsSchema)?.texts ?? null;
  writeAtomic(kept, `${JSON.stringify({ texts })}\n`);
  return texts.map((t, i) => before !== null && before[i] !== t);
}

/** The folder line from `from` on whose words hold `probe`'s first or last words; -1 for none. */
function lineOf(
  lines: readonly { readonly words: string }[],
  probe: string,
  from: number,
  end: boolean,
): number {
  const words = norm(probe).split(" ");
  const key = (end ? words.slice(-5) : words.slice(0, 5)).join(" ");
  if (key === "") return -1;
  const at = lines.findIndex((l, i) => i >= from && l.words.includes(key));
  return at;
}

/** The folder lines a page's words open and close with, by index; null when its first words are not found. */
export interface PageSpan {
  readonly first: number;
  readonly last: number;
}

/** Each page's span of folder lines, in order. */
export function pageSpans(
  body: readonly (readonly string[])[],
  lines: readonly BodyLine[],
): (PageSpan | null)[] {
  let from = 0;
  return body.map((ls) => {
    const first = lineOf(lines, ls[0] ?? "", from, false);
    if (first < 0) return null;
    const last = lineOf(lines, ls.at(-1) ?? "", first, true);
    from = last < 0 ? first : last;
    return { first, last: last < 0 ? first : last };
  });
}

/** "{abc123} to {def456}", the folder lines a page's words open and close with; "" when not found. */
export function pageAnchors(
  body: readonly (readonly string[])[],
  lines: readonly BodyLine[],
): string[] {
  return pageSpans(body, lines).map((s) => {
    if (s === null) return "";
    const a = lines[s.first]?.anchor ?? "";
    const b = lines[s.last]?.anchor ?? a;
    return a === b ? `{${a}}` : `{${a}} to {${b}}`;
  });
}

/** The pages each table's rows are on, by the table's anchor: a line is on the page whose span starts at or before it. */
export function tablePages(
  spans: readonly (PageSpan | null)[],
  pages: readonly number[],
  lines: readonly BodyLine[],
): Map<string, Set<number>> {
  const out = new Map<string, Set<number>>();
  spans.forEach((s, k) => {
    if (s === null) return;
    const next = spans.slice(k + 1).find((x) => x !== null)?.first ?? lines.length;
    for (let i = s.first; i < Math.max(next, s.last + 1); i++) {
      const table = lines[i]?.row?.table;
      if (table !== undefined) out.set(table, new Set([...(out.get(table) ?? []), pages[k] ?? 0]));
    }
  });
  return out;
}

/** At most this many tables are named; the rest are counted. */
const NAMED = 5;

/**
 * Each table whose rows run from one drawn page onto the next where its first row does not repeat, with the moves its
 * line takes, so a model that sees the break can fix it. `pages`: each span's page number.
 */
export function headlessBreaks(
  pages: readonly number[],
  spans: readonly (PageSpan | null)[],
  lines: readonly BodyLine[],
): string[] {
  const out: string[] = [];
  spans.forEach((s, i) => {
    const prev = spans[i - 1];
    const page = pages[i] ?? 0;
    if (s === null || prev === null || prev === undefined || pages[i - 1] !== page - 1) return;
    const before = lines[prev.last]?.row;
    const after = lines[s.first]?.row;
    if (
      before === undefined ||
      after === undefined ||
      before.table !== after.table ||
      after.repeats
    )
      return;
    const rows = [
      ...new Set(lines.flatMap((l) => (l.row?.table === after.table ? [l.anchor] : []))),
    ];
    const there = rows.length - rows.indexOf(lines[s.first]?.anchor ?? "");
    out.push(
      `page ${page - 1}: the table {${after.table}} runs onto page ${page} (${there} of its ${rows.length} rows), where its first row does not repeat: [header row] on its ⟦table⟧ line repeats that row at the top of each page; [kept on one page] keeps the table on one page where it fits.`,
    );
  });
  return out.length <= NAMED
    ? out
    : [
        ...out.slice(0, NAMED),
        `${out.length - NAMED} more tables run onto a page with no header row.`,
      ];
}

/**
 * Each short note under a table that a page break parts from it: the table, all on one page, ends it, and the note
 * under it, the one line before the next heading or the end, opens the next page; with the move that keeps them
 * together. `pages`: each span's page number.
 */
export function strandedNotes(
  pages: readonly number[],
  spans: readonly (PageSpan | null)[],
  lines: readonly BodyLine[],
): string[] {
  const out: string[] = [];
  spans.forEach((s, i) => {
    const prev = spans[i - 1];
    const page = pages[i] ?? 0;
    if (s === null || prev === null || prev === undefined || pages[i - 1] !== page - 1) return;
    const note = lines[s.first];
    const table = lines[s.first - 1]?.row?.table;
    if (note === undefined || table === undefined || note.row !== undefined) return;
    // A long line goes on in {anchor}+ lines of its anchor.
    const own = lines.filter((l) => l.anchor === note.anchor);
    const next = lines.slice(s.first + 1).find((l) => l.anchor !== note.anchor);
    if (
      note.heading === true ||
      note.item === true ||
      (next !== undefined && next.heading !== true)
    )
      return;
    const words = own.flatMap((l) => l.words.split(" ")).filter((w) => w !== "").length;
    const top = lines.findIndex((l) => l.row?.table === table);
    if (words === 0 || words > NOTE_WORDS || top < prev.first) return;
    out.push(
      `page ${page - 1}: the table {${table}} ends the page and the note under it, {${note.anchor}}, opens page ${page}: [cells keep with next] on the table's ⟦table⟧ line keeps the two on one page.`,
    );
  });
  return out;
}

/** What ao look says of a Word file's drawn pages from its folder: each page's lines, and its tables' faults. */
export interface WordPages {
  readonly anchors: readonly string[];
  readonly breaks: readonly string[];
}
export const NO_PAGES: WordPages = { anchors: [], breaks: [] };

/** `body`: each drawn page's words, `pages` its number. */
export function wordPages(
  body: readonly (readonly string[])[],
  pages: readonly number[],
  folder: string,
): WordPages {
  const lines = folderLines(folder);
  const spans = pageSpans(body, lines);
  return {
    anchors: pageAnchors(body, lines),
    breaks: [...headlessBreaks(pages, spans, lines), ...strandedNotes(pages, spans, lines)],
  };
}
