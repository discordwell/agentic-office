// What ao look says of each page of a Word file, so a model can tell whether a block fits without reading spacing from
// the file's XML. A page's words leave out the lines that repeat on most pages, its header and footer; it names
// the anchors of the folder's lines that open and close it, and says when a save changed it since the last look.
import { existsSync, readdirSync, readFileSync } from "node:fs";
import { join } from "node:path";
import { z } from "zod";
import { plural } from "@agentic-office/contracts/view";
import { folderText } from "@agentic-office/host/page-marks";
import { readJson, writeJson } from "@agentic-office/host/state";
import { keptWhole } from "@agentic-office/service/core";
import { inFolderOrder, NOTE_WORDS, PAPERS } from "@agentic-office/service/folder";
import { drawnOf, marginLines, type DrawnOf } from "./drawn-words.ts";
import { emptiedNotes } from "./emptied-page.ts";
import { feetDown, linesDown } from "./lines-down.ts";
import { loneHeads } from "./lone-head.ts";
import { placed } from "./page-ends.ts";
import { noteLine } from "./page-note.ts";
import { isFew, pageNotes, spansOf } from "./page-notes.ts";
import { splitTables } from "./split-table.ts";

export interface PageText {
  readonly page: number;
  readonly lines: readonly string[];
  /** Each line's foot as a share of the page's height, where the drawing gives it. */
  readonly feet?: readonly number[];
  /** Each line's top, as its foot. */
  readonly tops?: readonly number[];
}

/** A line's words in small letters, its punctuation and marks as spaces. */
export const norm = (s: string): string =>
  s
    .toLowerCase()
    .replace(/[^\p{L}\p{N}]+/gu, " ")
    .trim();
/** A roman numeral, as a front matter's header or footer numbers its pages. */
const ROMAN = /^m{0,4}(?:cm|cd|d?c{0,3})(?:xc|xl|l?x{0,3})(?:ix|iv|v?i{0,3})$/u;
/** A line with its numbers, roman ones too, made one sign, as a header's page number differs from page to page. */
export const shape = (s: string): string =>
  norm(s)
    .split(" ")
    .map((w) => (w !== "" && ROMAN.test(w) ? "#" : w.replace(/\p{N}+/gu, "#")))
    .join(" ");

/**
 * How far apart, as a share of the page's height, a line's place on two pages may be and still be one header's or
 * footer's: a table's rows of one shape ("Day 13", "Day 14") on two pages sit at other places, and are the body's.
 */
const SAME_PLACE = 0.01;

/** A header or footer says one thing once or twice a page: words that stand oftener on one are the body's rows. */
const TWICE = 2;

/**
 * Whether each line of each page is the body's: not one that repeats on at least half the pages, two at least, at the
 * same place on each where the drawing gives its place, unless some page has it, its numbers aside, more than TWICE. A
 * line of numbers alone may still be a page number, however many of the body's there are.
 */
export function bodyFlags(pages: readonly PageText[]): boolean[][] {
  const at = new Map<string, { page: number; foot: number | undefined }[]>();
  const rows = new Set<string>();
  for (const p of pages) {
    const counts = new Map<string, number>();
    for (const s of p.lines.map(shape)) counts.set(s, (counts.get(s) ?? 0) + 1);
    for (const [s, n] of counts) if (n > TWICE && /\p{L}/u.test(s)) rows.add(s);
  }
  pages.forEach((p, page) =>
    p.lines.forEach((l, k) => {
      const s = shape(l);
      const list = at.get(s) ?? [];
      list.push({ page, foot: p.feet?.[k] });
      at.set(s, list);
    }),
  );
  const often = Math.max(2, Math.ceil(pages.length / 2));
  const repeats = (s: string, foot: number | undefined): boolean => {
    if (rows.has(s)) return false;
    const near = (at.get(s) ?? []).filter(
      (x) => foot === undefined || x.foot === undefined || Math.abs(x.foot - foot) <= SAME_PLACE,
    );
    return new Set(near.map((x) => x.page)).size >= often;
  };
  return pages.map((p) =>
    p.lines.map((l, k) => norm(l) !== "" && (pages.length < 2 || !repeats(shape(l), p.feet?.[k]))),
  );
}

/** Each page's lines less those that repeat on at least half the pages, two at least. */
export function bodyLinesOf(pages: readonly PageText[]): string[][] {
  const flags = bodyFlags(pages);
  return pages.map((p, i) => p.lines.filter((_, k) => flags[i]?.[k] === true));
}

/** How many lines each page's body draws one under another, those side by side once (lines-down.ts). */
export function bodyCountsOf(pages: readonly PageText[]): number[] {
  const flags = bodyFlags(pages);
  return pages.map((p, i) => linesDown(p, flags[i] ?? []));
}

/** How far down each page its body's text runs, as a share of the page's height; null where the drawing says not. */
export function bodyFeetOf(pages: readonly PageText[]): (number | null)[] {
  const flags = bodyFlags(pages);
  return pages.map((p, i) => {
    const feet = (p.feet ?? []).filter((_, k) => flags[i]?.[k] === true);
    return feet.length === 0 ? null : Math.max(...feet);
  });
}

/**
 * Each page's step from one body line to the next, as a share of the page's height: the median gap between the feet
 * of its lines one under another; null where fewer than two lie so.
 */
export function bodyStepsOf(pages: readonly PageText[]): (number | null)[] {
  const flags = bodyFlags(pages);
  return pages.map((p, i) => {
    const feet = feetDown(p, flags[i] ?? []);
    const gaps = feet
      .slice(1)
      .map((f, k) => f - (feet[k] ?? f))
      .sort((a, b) => a - b);
    return gaps[Math.floor(gaps.length / 2)] ?? null;
  });
}

/** A table's row's table, whether its first row repeats, and whether it lays out lines, which want no header row. */
interface RowOf {
  readonly table: string;
  readonly repeats: boolean;
  readonly layout: boolean;
  /** Whether it is a sheet of labels: every row of exact height, as the save reads one too (diff/table-keep.ts). */
  readonly labels?: true;
}

/** A folder body line: its anchor and words, and for a table's row, its table (RowOf). */
export interface BodyLine {
  readonly anchor: string;
  readonly words: string;
  /** What a page draws of it. */
  readonly draws: DrawnOf;
  readonly row?: RowOf;
  /** A row whose every cell of words is bold or filled, as a header row's are. */
  readonly head?: true;
  /** Kept with the next, by its own [ ] or its style's line in styles.md. */
  readonly keeps?: true;
  /** A ⟦table⟧ line: whether its words keep the table whole on one page. */
  readonly table?: { readonly whole: boolean };
  /** A # heading line's level. */
  readonly heading?: number;
  /** A list item's line. */
  readonly item?: true;
  /** A line of a page or section break alone, which draws no words. */
  readonly breaks?: true;
  /** Its own or its style's page break before. */
  readonly pageBreak?: true;
  /** A page break before that its own [ ] says. */
  readonly ownBreak?: true;
  /** Where its space before and after is set: `its line's own [6 pt after]`, or its style's line in styles.md. */
  readonly spacing?: string;
  /**
   * A line a section ends with, its ⟦section break⟧ or the body's last: how far down a page that section's text may
   * run, as a share of the page's height.
   */
  readonly foot?: number;
  /** The same line, where that section's text stands in columns. */
  readonly columns?: true;
}

/** A table line's words that keep the table whole on one page (folder/docx/render/table-look.ts). */
const WHOLE = ["kept on one page", "cells keep with next"];
/** A line that holds only page and section breaks. */
const BREAK = /^(?:⟦(?:page break|section break · [^⟧]*)⟧)+$/u;
/** The body's last line, which holds the last section's page setup and no anchor. */
const END = /^\[([^\]]*)\] ⟦end of the document⟧$/u;

/**
 * How far down a page its text may run, as a share of the page's height, from a section's page setup as its line
 * shows it: "A4 portrait" or "595.3 × 841.9 pt portrait", and "margins 72 pt" or "margins … pt bottom …".
 */
function textFoot(look: readonly string[]): number | undefined {
  const paper = look.map((w) => /^(.+) (portrait|landscape)$/u.exec(w)).find((m) => m !== null);
  const size = /^([\d.]+) × ([\d.]+) pt$/u.exec(paper?.[1] ?? "");
  const named = PAPERS.find(([name]) => name === paper?.[1]);
  const height =
    size !== null
      ? Number(size[2])
      : named === undefined
        ? NaN
        : (paper?.[2] === "landscape" ? named[1] : named[2]) / 20;
  const margins = look.find((w) => w.startsWith("margins ")) ?? "";
  const bottom = Number(
    /^margins ([\d.]+) pt$|([\d.]+) pt bottom/u.exec(margins)?.slice(1).find(Boolean),
  );
  const foot = (height - bottom) / height;
  return Number.isFinite(foot) && foot > 0 ? foot : undefined;
}

/** A styles.md line's spacing words, which a save reads back (folder/docx/render/styles.ts). */
const SPACING = /^[\d.]+ pt (?:before|after)$/u;

interface StyleRow {
  readonly breaks: boolean;
  readonly keeps: boolean;
  /** The line by its key, its style's name and spacing: `the "no marker" line of styles.md (Normal · 6 pt after)`. */
  readonly said: string;
  readonly spaced: boolean;
}

/** Each styles.md line by its key ("#", "no marker", "[Caption]"). */
function styleRows(text: string): Map<string, StyleRow> {
  const out = new Map<string, StyleRow>();
  for (const l of text.split("\n")) {
    const m = /^(\[[^\]]+\]|#{1,9}|-|no marker) +(.+)$/u.exec(l);
    if (m === null) continue;
    const key = m[1] ?? "";
    const items = (m[2] ?? "").split(" · ");
    const spacing = items.filter((w) => SPACING.test(w));
    // A [tag] line names its style; a marker's line names it first.
    const words = [...(key.startsWith("[") ? [] : [items[0] ?? ""]), ...spacing].join(" · ");
    out.set(key, {
      breaks: items.includes("page break before"),
      keeps: items.includes("keep with next"),
      said: `the "${key}" line of styles.md (${words})`,
      spaced: spacing.length > 0,
    });
  }
  return out;
}

/**
 * A ⟦table⟧ line's table, after its [ ] words: whether its first row repeats on each page, and whether it lays out
 * lines of the document (Word's Normal Table, as a save gives a table made of the document's own lines, or [no
 * header row] on its line); null for any other line.
 */
function tableOf(anchor: string, raw: string): RowOf | null {
  const words = /^(?:\[[^\]]*\] )+/u.exec(raw)?.[0] ?? "";
  const head = /^⟦table · [^⟧]*⟧/u.exec(raw.slice(words.length))?.[0];
  if (head === undefined) return null;
  return {
    table: anchor,
    repeats: head.includes(" · header row · "),
    layout: head.endsWith(" · Normal Table⟧") || words.includes("no header row"),
  };
}

/** A row's word for an exact height, [height 143.5 mm], not [height at least …]. */
const EXACT = /^height \d/u;

/** A row's words, whose every cell that has some is bold or filled. */
function isHead(row: string): boolean {
  const cells = row.split(/(?<!\\)\|/u).map((c) => c.trim());
  const some = cells.filter((c) => c !== "");
  return some.length > 0 && some.every((c) => /^(?:\[[^\]]*\] )?\*\*.*\*\*$|^\[[^\]]*\bshaded /u.test(c));
}

/** The texts of the folder's body files, in order; none when the file has no folder. */
export function bodyTexts(folder: string): string[] {
  const one = join(folder, "body.md");
  const dir = join(folder, "body");
  const files = existsSync(one)
    ? [one]
    : existsSync(dir)
      ? readdirSync(dir)
          .filter((f) => f.endsWith(".md"))
          .map((f) => `body/${f}`)
          .sort(inFolderOrder)
          .map((path) => join(folder, path))
      : [];
  return files.map(folderText);
}

/** The folder's body lines, in order; none when the file has no folder. A {anchor}+ line goes on its line's row. */
export function folderLines(folder: string): BodyLine[] {
  const styles = join(folder, "styles.md");
  return bodyLinesIn(bodyTexts(folder), existsSync(styles) ? readFileSync(styles, "utf8") : "");
}

/** The body lines of the folder's body files' texts, in their order; `styles`: styles.md's text. */
export function bodyLinesIn(texts: readonly string[], styles = ""): BodyLine[] {
  const out: BodyLine[] = [];
  const rows = styleRows(styles);
  let table: RowOf | null = null;
  const loose = new Set<string>();
  for (const text of texts)
    for (const l of text.split("\n")) {
      const end = END.exec(l);
      const last = out.at(-1);
      // The body's last line ends the last section, unless a section break ends the body.
      if (end !== null && last !== undefined && last.foot === undefined)
        out[out.length - 1] = withFoot(last, (end[1] ?? "").split(" · "));
      const m = /^\{([0-9a-z]{6})\} ?(.*)$/u.exec(l);
      if (m === null) continue;
      const anchor = m[1] ?? "";
      const raw = m[2] ?? "";
      const rest = raw.replace(/^\[[^\]]*\] /u, "");
      const goesOn = raw.startsWith("+") && out.at(-1)?.anchor === anchor;
      if (!goesOn) table = tableOf(anchor, raw) ?? (rest.startsWith("|") ? table : null);
      const row =
        table !== null && table.table !== anchor && (goesOn || rest.startsWith("|")) ? table : null;
      // A cell's own [ ] is no words of its row.
      const plain = row === null ? rest : rest.replace(/(?<=\| )\[[^\]]*\] /gu, "");
      const words = norm(plain.replace(/\]\{[^}]*\}/gu, ""));
      const marks = goesOn ? null : /^#{1,9}(?= )/u.exec(rest);
      const heading = marks === null ? {} : { heading: marks[0].length };
      const item = !goesOn && /^ *- /u.test(rest) ? { item: true as const } : {};
      const breaks = BREAK.test(rest) ? { breaks: true as const } : {};
      const look = /^\[([^\]]*)\] /u.exec(raw)?.[1]?.split(" · ") ?? [];
      const own =
        table?.table === anchor && !goesOn
          ? { table: { whole: WHOLE.some((w) => look.includes(w)) } }
          : {};
      const line: BodyLine = {
        anchor,
        words,
        draws: drawnOf(plain, row !== null),
        ...(row === null ? {} : { row, ...(isHead(rest) ? { head: true as const } : {}) }),
        ...own,
        ...heading,
        ...item,
        ...breaks,
        ...(goesOn || row !== null ? {} : styleFacts(rows, look, rest)),
      };
      out.push(/⟦section break · /u.test(rest) ? withFoot(line, look) : line);
      if (row !== null && !goesOn && !look.some((w) => EXACT.test(w))) loose.add(row.table);
    }
  // A sheet of labels has no header row either.
  return out.map((l) =>
    l.row === undefined || loose.has(l.row.table)
      ? l
      : { ...l, row: { ...l.row, layout: true, labels: true } },
  );
}

/**
 * A paragraph's page break before and where its spacing is set, from its [ ] words (`look`) and its style's line,
 * the style its [ ] names first, else its marker's.
 */
function styleFacts(
  rows: ReadonlyMap<string, StyleRow>,
  look: readonly string[],
  rest: string,
): Pick<BodyLine, "pageBreak" | "ownBreak" | "spacing" | "keeps"> {
  const marker = /^(#{1,9}) /u.exec(rest)?.[1] ?? (/^ *- /u.test(rest) ? "-" : "no marker");
  const style = rows.get(`[${look[0] ?? ""}]`) ?? rows.get(marker);
  const own = look.filter((w) => SPACING.test(w));
  const spacing =
    own.length > 0
      ? `its line's own [${own.join(" · ")}]`
      : style?.spaced === true
        ? style.said
        : undefined;
  return {
    ...(look.includes("page break before") || style?.breaks === true
      ? { pageBreak: true as const }
      : {}),
    ...(look.includes("page break before") ? { ownBreak: true as const } : {}),
    ...(look.includes("keep with next") ||
    (style?.keeps === true && !look.includes("not kept with next"))
      ? { keeps: true as const }
      : {}),
    ...(spacing === undefined ? {} : { spacing }),
  };
}

/** The line given the text foot of the section it ends, where its page setup words give one. */
function withFoot(line: BodyLine, look: readonly string[]): BodyLine {
  const foot = textFoot(look);
  const columns = look.some((w) => /^\d+ columns$/u.test(w)) ? { columns: true as const } : {};
  return foot === undefined ? line : { ...line, foot, ...columns };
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
  const headings = new Set(lines.flatMap((l) => (l.heading !== undefined ? [l.words] : [])));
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
  writeJson(kept, { texts });
  return texts.map((t, i) => before !== null && before[i] !== t);
}

/**
 * A page's opening and closing line are found by all their words, as lines of one pattern begin or end alike, else by
 * this many of them.
 */
const PROBE = 5;

/**
 * The folder line from `from` on whose words hold `key`, as whole words: a page that opens with the one-letter heading
 * "A" is not found inside "back" on the line before it. -1 for none.
 */
function lineWith(
  lines: readonly { readonly words: string }[],
  key: readonly string[],
  from: number,
): number {
  const words = ` ${key.join(" ")} `;
  return words.trim() === ""
    ? -1
    : lines.findIndex((l, i) => i >= from && ` ${l.words} `.includes(words));
}

/**
 * The folder line from `from` on that a page's drawn lines `ls` end on. A last line of a word or two, as a row's last
 * cell is, is looked for with the words drawn before it first: alone, they may stand in a line further up.
 */
function closingLine(
  lines: readonly { readonly words: string }[],
  ls: readonly string[],
  from: number,
): number {
  const wordsOf = (some: readonly string[]): string[] =>
    norm(some.join(" ")).split(" ").slice(-PROBE);
  const own = wordsOf(ls.slice(-1));
  const whole = norm(ls.at(-1) ?? "").split(" ");
  const held = whole.length > PROBE ? lineWith(lines, whole, from) : -1;
  if (held >= 0) return held;
  const tail = wordsOf(ls.slice(-PROBE));
  for (let k = tail.length; k > own.length; k--) {
    const at = lineWith(lines, tail.slice(-k), from);
    if (at >= 0) return at;
  }
  return lineWith(lines, own, from);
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
    const words = norm(ls[0] ?? "").split(" ");
    const whole = lineWith(lines, words, from);
    const first = whole >= 0 ? whole : lineWith(lines, words.slice(0, PROBE), from);
    if (first < 0) return null;
    const last = closingLine(lines, ls, first);
    from = last < 0 ? first : last;
    return { first, last: last < 0 ? first : last };
  });
}

/** "{abc123} to {def456}", the folder lines a page's words open and close with; "" when not found. */
export function pageAnchors(
  body: readonly (readonly string[])[],
  lines: readonly BodyLine[],
): string[] {
  return pageSpans(body, lines).map((s) => spanAnchors(s, lines));
}

function spanAnchors(s: PageSpan | null, lines: readonly BodyLine[]): string {
  if (s === null) return "";
  const a = lines[s.first]?.anchor ?? "";
  const b = lines[s.last]?.anchor ?? a;
  return a === b ? `{${a}}` : `{${a}} to {${b}}`;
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
 * line takes, so a model that sees the break can fix it; a table that lays out lines has no header row to repeat.
 * `pages`: each span's page number; `told`: the spans another note names the break before; `most`: how many are named.
 */
export function headlessBreaks(
  pages: readonly number[],
  spans: readonly (PageSpan | null)[],
  lines: readonly BodyLine[],
  told: ReadonlySet<number> = new Set(),
  most: number = NAMED,
): string[] {
  const out: string[] = [];
  spans.forEach((s, i) => {
    if (told.has(i)) return;
    const prev = spans[i - 1];
    const page = pages[i] ?? 0;
    if (s === null || prev === null || prev === undefined || pages[i - 1] !== page - 1) return;
    const before = lines[prev.last]?.row;
    const after = lines[s.first]?.row;
    if (
      before === undefined ||
      after === undefined ||
      before.table !== after.table ||
      after.repeats ||
      after.layout
    )
      return;
    const rows = [
      ...new Set(lines.flatMap((l) => (l.row?.table === after.table ? [l.anchor] : []))),
    ];
    const there = rows.length - rows.indexOf(lines[s.first]?.anchor ?? "");
    // A table the save's rule lets break (keptWhole) is not asked to keep whole.
    const whole = keptWhole(rows.length)
      ? "; [kept on one page] keeps the table on one page where it fits"
      : "";
    out.push(
      `page ${page - 1}: the table {${after.table}} runs onto page ${page} (${there} of its ${rows.length} rows), where its first row does not repeat: [header row] on its ⟦table⟧ line repeats that row at the top of each page${whole}.`,
    );
  });
  return out.length <= most
    ? out
    : [
        ...out.slice(0, most),
        `${out.length - most} more tables run onto a page with no header row.`,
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
      note.heading !== undefined ||
      note.item === true ||
      (next !== undefined && next.heading === undefined)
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

/** A page's body of at most this many drawn lines, all the end of one section, holds that end alone. */
const TAIL = 5;

/**
 * Each page that holds only the end of a section begun on an earlier page, at most TAIL drawn lines (so a page Word
 * breaks a few lines earlier is named too), before the next section's heading or the document's end; with the one-line
 * moves that keep that end with what is before it or start the section on a new page. `drawn`: each page's count of
 * body lines; `named`: the pages a table's note names already, which get no second note.
 */
export function strandedTails(
  pages: readonly number[],
  spans: readonly (PageSpan | null)[],
  lines: readonly BodyLine[],
  drawn: readonly number[],
  named: ReadonlySet<number>,
): string[] {
  return spans.flatMap((s, i) => {
    const prev = spans[i - 1];
    const page = pages[i] ?? 0;
    const n = drawn[i] ?? 0;
    if (s === null || prev === null || prev === undefined || pages[i - 1] !== page - 1) return [];
    if (n === 0 || n > TAIL || named.has(page) || lines[s.first]?.row?.labels) return [];
    const head = lines.findLastIndex((l, k) => k < s.first && l.heading !== undefined);
    if (head < 0 || head > prev.last || lines.slice(s.first, s.last + 1).some((l) => l.heading !== undefined))
      return [];
    const next = lines.slice(s.last + 1).find((l) => l.words !== "" && l.breaks !== true);
    if (next !== undefined && next.heading === undefined) return [];
    const first = lines[s.first]?.anchor;
    // The drawn line before them: a ⟦table⟧ line draws none.
    const before = lines.findLast(
      (l, k) => k < s.first && l.anchor !== first && l.words !== "" && l.table === undefined,
    );
    const table = before?.row?.table;
    const keep =
      before === undefined || before.heading !== undefined
        ? null
        : table === undefined
          ? `[keep with next] on the line before them, {${before.anchor}}, keeps it with them`
          : lines[s.first]?.row?.table === table && keptWhole(rowsIn(lines, table).length)
            ? `[kept on one page] on the ⟦table⟧ line {${table}} keeps its rows together`
            : null;
    const start = spans.some((x) => x?.first === head)
      ? null
      : "[page break before] on its heading's line starts the section on a new page";
    const moves = [keep, start].filter((m) => m !== null);
    return [
      `page ${page}: it holds only the end of the section {${lines[head]?.anchor ?? ""}}, ${plural(n, "line")} carried over from page ${page - 1}, before ${next === undefined ? "the document's end" : "the next section's heading"}: ${moves.length === 0 ? `cut or condense the section so it ends on page ${page - 1}` : moves.join(", or ")}.`,
    ];
  });
}

/** A page whose text ends a section with at most this many lines of room left in ao's layout is named. */
const SPARE = 2;

/** A page or section break line that starts a new page: not a continuous or next-column section break. */
export const breaksPage = (l: BodyLine): boolean => l.breaks === true && /\bpage\b/u.test(l.words);

/** Whether the line at `k` opens a page: its page break before, a page break line before it, or the body's start. */
function opensPage(lines: readonly BodyLine[], k: number): boolean {
  if (lines[k]?.pageBreak === true) return true;
  const before = lines.slice(0, k).findLast((l) => l.words !== "");
  return before === undefined || breaksPage(before);
}

/** What the text after the line at `k` ends at, a new page after it; null where the text runs on. */
function endAfter(lines: readonly BodyLine[], k: number): string | null {
  const next = lines.slice(k + 1).find((l) => l.words !== "");
  if (next === undefined) return "the document's end";
  if (next.heading !== undefined && next.pageBreak === true)
    return "the next heading, which starts a new page";
  return breaksPage(next) || next.pageBreak === true ? "a page break" : null;
}

/**
 * Each page whose text ends a section run on from an earlier page, before the document's end, a page break or a
 * heading that starts a new page, with at most SPARE lines of room left: Word sets text a little longer than ao's
 * layout and can carry the section's last entry onto a page of its own. `ends`: each page's last body line; `feet` and
 * `steps`: how far down each page its text runs and its step from line to line; `named`: pages a note names already.
 */
export function fullEnds(
  pages: readonly number[],
  spans: readonly (PageSpan | null)[],
  lines: readonly BodyLine[],
  ends: readonly string[],
  room: { readonly feet: readonly (number | null)[]; readonly steps: readonly (number | null)[] },
  named: ReadonlySet<number>,
): string[] {
  return spans.flatMap((s, i) => {
    const prev = spans[i - 1];
    const page = pages[i] ?? 0;
    const foot = room.feet[i] ?? null;
    const step = room.steps[i] ?? null;
    if (s === null || prev === null || prev === undefined || pages[i - 1] !== page - 1) return [];
    if (foot === null || step === null || named.has(page) || opensPage(lines, s.first)) return [];
    // The page's last drawn line ends its folder line: the paragraph does not run on.
    const last = lines[s.last];
    const tail = norm(ends[i] ?? "")
      .split(" ")
      .slice(-5)
      .join(" ");
    if (last === undefined || tail === "" || !last.words.endsWith(tail)) return [];
    const after = endAfter(lines, s.last);
    const text = lines.slice(s.last).find((l) => l.foot !== undefined)?.foot;
    if (after === null || text === undefined) return [];
    const left = (text - foot) / step;
    if (left > SPARE) return [];
    const head = lines.findLast((l, k) => k <= s.last && l.heading !== undefined);
    const fix =
      last.spacing === undefined
        ? `make room on page ${page}: where the words are yours to shorten, condense the section by a line or two; a person's own account, or wording the document must carry, is not cut for this`
        : `make room on page ${page} in one line: less space before or after its paragraphs, on ${last.spacing}`;
    return [
      `page ${page}: ${head === undefined ? `its text runs to ${after}` : `it ends the section {${head.anchor}} before ${after}`}, with ${left < 1 ? "less than a line" : `about ${plural(Math.round(left), "line")}`} of room left in ao's layout; Word sets text a little longer and may carry its last entry, {${last.anchor}}, onto a page of its own: ${fix}.`,
    ];
  });
}

/** A table's row anchors, in order: a row's {anchor}+ lines are its own. */
export const rowsIn = (lines: readonly BodyLine[], table: string): string[] => [
  ...new Set(lines.flatMap((l) => (l.row?.table === table ? [l.anchor] : []))),
];

const KEEP_LAST = "[last rows kept] on its ⟦table⟧ line keeps its last two rows together";

/**
 * Each page a table runs onto with one row of it alone, under the rows that repeat there: the row the page before ends
 * on is the table's last but one, and the page does not open past the last. A last row with no words is found on no
 * page, so the page before ends on the row above it wherever it is drawn. A sheet of labels may break between any two
 * rows, as the labels are cut apart. `pages`: each span's page number; `told`: the spans another note names the break
 * before.
 */
export function loneRows(
  pages: readonly number[],
  spans: readonly (PageSpan | null)[],
  lines: readonly BodyLine[],
  told: ReadonlySet<number> = new Set(),
): string[] {
  return spans.flatMap((s, i) => {
    if (told.has(i)) return [];
    const prev = spans[i - 1];
    const page = pages[i] ?? 0;
    if (prev === null || prev === undefined || pages[i - 1] !== page - 1) return [];
    const ends = lines[prev.last];
    if (ends?.row === undefined || ends.row.labels) return [];
    const rows = rowsIn(lines, ends.row.table);
    const last = lines.findLastIndex((l) => l.anchor === rows.at(-1));
    if (rows.indexOf(ends.anchor) !== rows.length - 2 || (s?.first ?? -1) > last) return [];
    return [
      `page ${page}: the table {${ends.row.table}} runs onto it with its last row alone, {${rows.at(-1) ?? ""}}: ${KEEP_LAST}.`,
    ];
  });
}

/** A page whose body text ends above this share of its height leaves much of it empty. */
export const GAP = 0.7;

/**
 * Each page that ends well short of its foot before a table kept whole on one page opens the next page, the table or
 * the heading over it: the table moved there whole, though the save's rule lets a table that long break (keptWhole).
 * `feet`: how far down each page its text runs.
 */
export function wholeGaps(
  pages: readonly number[],
  spans: readonly (PageSpan | null)[],
  lines: readonly BodyLine[],
  feet: readonly (number | null)[],
): string[] {
  return spans.flatMap((_, i) => {
    const next = spans[i + 1];
    const foot = feet[i] ?? null;
    const page = pages[i] ?? 0;
    if (next === null || next === undefined || foot === null || foot >= GAP) return [];
    if (pages[i + 1] !== page + 1) return [];
    const open = lines[next.first];
    const under = lines[next.first + 1];
    const table =
      open?.row !== undefined && rowsIn(lines, open.row.table)[0] === open.anchor
        ? open.row.table
        : open?.heading !== undefined && under?.table !== undefined
          ? under.anchor
          : null;
    const own = lines.find((l) => l.anchor === table && l.table !== undefined);
    if (table === null || own?.table?.whole !== true) return [];
    if (keptWhole(rowsIn(lines, table).length)) return [];
    return [
      `page ${page}: its text ends ${Math.round(foot * 100)}% of the way down the page, since the table {${table}}, kept on one page, moved whole to page ${page + 1}: ${KEEP_LAST} in place of its whole keep, so the table starts on page ${page}.`,
    ];
  });
}

/** What ao look says of a Word file's drawn pages from its folder: each page's lines, and its tables' faults. */
export interface WordPages {
  readonly anchors: readonly string[];
  readonly breaks: readonly string[];
}
export const NO_PAGES: WordPages = { anchors: [], breaks: [] };

/**
 * `body`: each drawn page's words, `pages` its number, `feet` how far down each runs and `steps` its step from one
 * line to the next; `said`: the pages another note names already; `laid`: the pages as drawn, for where their lines
 * stand.
 */
export function wordPages(
  body: readonly (readonly string[])[],
  pages: readonly number[],
  folder: string,
  feet: readonly (number | null)[] = [],
  steps: readonly (number | null)[] = [],
  said: readonly number[] = [],
  laid: readonly PageText[] = [],
): WordPages {
  const lines = folderLines(folder);
  const guessed = pageSpans(body, lines);
  const laidOn = { pages: laid, lines, placing: placed(laid, lines, marginLines(folder)) };
  const known = spansOf(laidOn);
  const spans = guessed.map((s, i) => known[i] ?? s);
  const ends = pageNotes(laidOn);
  const heads = loneHeads(pages, spans, lines);
  const splits = splitTables(laid, spans, lines, new Set(heads.map((h) => h.next)));
  const told = new Set([...heads, ...splits].map((h) => h.next));
  const tables = [
    ...ends.filter((n) => !isFew(n)).map(noteLine),
    ...[...heads, ...splits].map((h) => h.said),
    ...headlessBreaks(pages, spans, lines, told),
    ...loneRows(pages, spans, lines, told),
    ...wholeGaps(pages, spans, lines, feet),
    ...strandedNotes(pages, spans, lines),
  ];
  // One note a page: a page a table's note names is not named again for a section's end.
  const named = new Set([
    ...said,
    ...tables.flatMap((t) => [...t.matchAll(/\bpage (\d+)\b/gu)].map((m) => Number(m[1]))),
  ]);
  const drawn = laid.length > 0 ? bodyCountsOf(laid) : body.map((b) => b.length);
  const tails = strandedTails(pages, spans, lines, drawn, named);
  const tailed = tails.map((t) => Number(/^page (\d+):/u.exec(t)?.[1]));
  const closing = body.map((b) => b.at(-1) ?? "");
  const full = fullEnds(pages, spans, lines, closing, { feet, steps }, new Set([...named, ...tailed]));
  // A page's few lines are said where no other note names the page.
  const few = ends.filter((n) => isFew(n) && !named.has(n.page) && !tailed.includes(n.page));
  const emptied = emptiedNotes(laidOn).filter((n) => !said.includes(n.page) && !tailed.includes(n.page));
  return {
    anchors: spans.map((s) => spanAnchors(s, lines)),
    breaks: [...tables, ...tails, ...few.map(noteLine), ...emptied.map(noteLine), ...full],
  };
}
