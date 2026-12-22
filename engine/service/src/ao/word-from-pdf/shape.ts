// The units of a PDF's pages (read.ts) as the blocks of a Word file. A heading's level is its tag's where the file is
// tagged (H1 to H6, deeper than 3 as 3), else its bookmark's depth, else its face's place among the headings' faces;
// a first heading larger than every other, with no bookmark, is the title. An item's list and level are lists.ts's. A
// paragraph or an item a page's or a column's end cuts goes on into the next
// page's or column's first; a text unit's lines ended short by hand part into paragraphs of their own (breaks.ts).
import type { InlineToken } from "@agentic-office/contracts";
import type { OutlineItem } from "@agentic-office/contracts";
import type { PdfModel, TextLine, TextSpan } from "../../core/pdf/read/index.ts";
import { displaySize } from "../../core/pdf/read/pages.ts";
import { cellsOf, columnEdge, endsBefore, linesApart, tabbed, turned, type Cell } from "./breaks.ts";
import { goneOn, gridOf, repeatsHead, type Grid } from "./grid.ts";
import type { Unit } from "./read.ts";
import { listsOf } from "./lists.ts";
import { seamOf } from "./seams.ts";
import { aboveTable, belowTable, headingSpace, median, overColumns, ownBefore, spacingOf } from "./spacing.ts";
import { faceReader, joined, mainFace, plainText, unitTokens } from "./text.ts";
import type { Face, HeadingLevel, WordBlock, WordList } from "./types.ts";

/** The blocks that take a space after of their own above a table. */
const SPACED: ReadonlySet<WordBlock["k"]> = new Set(["title", "subtitle", "heading", "paragraph"]);

/** A new file's own space after a paragraph, in points, which stays where the PDF shows none (core/starters/docx.ts). */
const STARTER_AFTER = 8;

export interface Shaped {
  readonly blocks: readonly WordBlock[];
  readonly body: Face | null;
  readonly title: Face | null;
  /** The face of the line under the title that heads nothing; null where there is none. */
  readonly subtitle: Face | null;
  readonly headings: ReadonlyMap<HeadingLevel, Face>;
  /** Body text's baseline pitch over its size, and the space between its paragraphs in points; null unmeasured. */
  readonly pitch: number | null;
  readonly after: number | null;
  /** The space before and after the title and each heading level, in points; null unmeasured. */
  readonly space: ReadonlyMap<HeadingLevel | "title" | "subtitle", { before: number | null; after: number | null }>;
  /** The tables not read as grids, written a row a paragraph, by page and row count. */
  readonly tables: readonly { readonly page: number; readonly rows: number }[];
  /** The lists its items make, each item's block naming its own by its place here. */
  readonly lists: readonly WordList[];
  /** The head rows a table repeats on its later pages, their words and pages: Word repeats the first. */
  readonly repeated: readonly { readonly page: number; readonly text: string }[];
}

const norm = (s: string): string => s.toLowerCase().replace(/\s+/gu, " ").trim();

/** Each bookmark's title by its depth from 1. */
function bookmarkDepths(items: readonly OutlineItem[], depth = 1, out = new Map<string, number>()) {
  for (const i of items) {
    if (!out.has(norm(i.title))) out.set(norm(i.title), depth);
    bookmarkDepths(i.children, depth + 1, out);
  }
  return out;
}

const capped = (n: number): HeadingLevel => (n <= 1 ? 1 : n === 2 ? 2 : 3);
const faceKey = (f: Face | null): string => (f === null ? "" : `${f.size}|${f.bold}`);

/** What a heading unit is: the title, the line under it that heads nothing, or a heading of a level. */
type Rank = HeadingLevel | "title" | "subtitle";

/** Each heading unit's level, or "title" or "subtitle"; by tag, bookmark, then face. */
function headingLevels(
  units: readonly Unit[],
  model: PdfModel,
  face: (s: TextSpan) => Face,
): Map<Unit, Rank> {
  const depths = bookmarkDepths(model.outline);
  const heads = units.filter((u) => u.k === "heading");
  const faceOf = (u: Unit): Face | null => mainFace(u.lines, face);
  const out = new Map<Unit, Rank>();
  for (const u of heads) {
    const tag = /^H([1-6])$/u.exec(u.tag ?? "")?.[1];
    const depth = depths.get(norm(u.lines.map((l) => l.text).join(" ")));
    if (u.tag === "Title") out.set(u, "title");
    else if (tag !== undefined) out.set(u, capped(Number(tag)));
    else if (depth !== undefined) out.set(u, capped(depth));
  }
  const first = units[0];
  const sizeOf = (u: Unit): number => faceOf(u)?.size ?? 0;
  if (first?.k === "heading" && first.page === 1 && !out.has(first)) {
    const others = heads.filter((u) => u !== first).map(sizeOf);
    if (others.every((s) => s < sizeOf(first))) out.set(first, "title");
  }
  // The line under the title is its subtitle where the heading after it is set larger: a heading heads no larger one.
  const [, under, after] = units;
  if (
    out.get(first as Unit) === "title" &&
    under?.k === "heading" &&
    after?.k === "heading" &&
    !out.has(under) &&
    sizeOf(under) < sizeOf(after)
  )
    out.set(under, "subtitle");
  // The rest by face, largest first: a face a leveled heading has keeps that level, and each other face goes one
  // level under the face before it, so a heading set larger than a tagged one is never placed below it.
  const known = new Map<string, HeadingLevel>();
  for (const [u, l] of out)
    if (typeof l === "number" && !known.has(faceKey(faceOf(u)))) known.set(faceKey(faceOf(u)), l);
  const left = heads.filter((u) => !out.has(u));
  const faces = [...new Set([...known.keys(), ...left.map((u) => faceKey(faceOf(u)))])].sort(
    (a, b) => Number(b.split("|")[0]) - Number(a.split("|")[0]) || (b > a ? 1 : -1),
  );
  const byFace = new Map<string, HeadingLevel>();
  let at = 0;
  for (const k of faces) {
    at = known.get(k) ?? at + 1;
    byFace.set(k, capped(at));
  }
  for (const u of left) out.set(u, byFace.get(faceKey(faceOf(u))) ?? 1);
  return out;
}

/** A table unit's rows: its lines grouped by baseline, each row's cells left to right. */
function rowsOf(lines: readonly TextLine[]): Cell[][] {
  const rows: TextLine[][] = [];
  for (const l of [...lines].sort((a, b) => a.base - b.base)) {
    const row = rows.at(-1);
    const head = row?.[0];
    if (row !== undefined && head !== undefined && Math.abs(head.base - l.base) <= 2) row.push(l);
    else rows.push([l]);
  }
  return rows.map((r) => r.sort((a, b) => a.rect.x0 - b.rect.x0).flatMap(cellsOf));
}

type Paragraph = Extract<WordBlock, { k: "paragraph" }>;
type Item = Extract<WordBlock, { k: "item" }>;

/** Whether `a` ends in a hyphen that parts a word `b` goes on with, wherever the reader took the second half to stand. */
const partsWord = (a: Paragraph | Item, b: Paragraph): boolean => seamOf(plainText(a.text), plainText(b.text)) === "open";

/** `a` with the words of `b` after its own, and the next line as close under it as under `b`. */
function runOn(a: Paragraph | Item, b: Paragraph): WordBlock {
  const text = joined(a.text, b.text);
  if (a.k === "item") return { ...a, text };
  const { tight: _, ...own } = a;
  return { ...own, text, ...(b.tight === true ? { tight: true } : {}) };
}

/**
 * The units a page starts that the page before did not run into: that page ends well above the deepest page foot,
 * or leaves more than half of itself empty under its text.
 */
function pageBreaks(units: readonly Unit[], body: Face | null, model: PdfModel): Set<Unit> {
  const foot = new Map<number, number>();
  const lastOf = new Map(units.map((u) => [u.page, u] as const));
  for (const u of units)
    for (const l of u.lines) foot.set(u.page, Math.max(foot.get(u.page) ?? 0, l.rect.bottom));
  // A page that ends in columns ends where its last one does.
  for (const u of units) if (u.lane !== null && lastOf.get(u.page) === u) foot.set(u.page, u.lines.at(-1)?.rect.bottom ?? 0);
  const full = Math.max(0, ...foot.values()) - 4 * (body?.size ?? 10);
  const half = (n: number): number => {
    const p = model.pages[n - 1];
    return p === undefined ? 0 : displaySize(p).h / 2;
  };
  const endsShort = (n: number): boolean => (foot.get(n) ?? 0) < Math.max(full, half(n));
  return new Set(
    units.filter((u, k) => {
      const prev = units[k - 1];
      return prev !== undefined && prev.page < u.page && endsShort(prev.page);
    }),
  );
}

const ENDS = /[.!?:;…]["'”’)\]]*$/u;

/** A paragraph a page's or column's end cuts: not ended where the reading turns, or the next goes on in lower case. */
function goesOn(a: WordBlock | undefined, b: WordBlock): boolean {
  if (a?.k !== "paragraph" || b.k !== "paragraph" || a.tight === true) return false;
  return !ENDS.test(plainText(a.text)) || /^\p{Ll}/u.test(plainText(b.text));
}

/** Whether one text stops within a sentence and the next goes on in lower case. */
const within = (a: readonly InlineToken[], b: readonly InlineToken[]): boolean => !ENDS.test(plainText(a)) && /^\p{Ll}/u.test(plainText(b));

export function shapeUnits(units: readonly Unit[], model: PdfModel): Shaped {
  const face = faceReader(model);
  const bodyUnits = units.filter((u) => u.k === "text" || u.k === "item");
  // The words of a file that is tables alone are its body text.
  const text = bodyUnits.length > 0 ? bodyUnits : units.filter((u) => u.k === "table");
  const body = mainFace(
    text.flatMap((u) => u.lines),
    face,
  );
  const levels = headingLevels(units, model, face);
  const { lists, of: items } = listsOf(units);
  const spacing = spacingOf(units, body);
  const gapBetween = median(units.flatMap((u, k) => (u.k === "item" && units[k - 1]?.k === "item" ? (spacing.gaps.get(u) ?? []) : [])));
  const space = headingSpace(units, levels, spacing);
  /** A line of a table's words, in points, as they stand in its rows: single where they are set in a size of their own. */
  const words = ({ look }: Grid): number =>
    look.face !== null && Math.abs(look.face.size - (body?.size ?? 10)) >= 0.5
      ? 1.15 * look.face.size
      : (spacing.pitch ?? 1.2) * (body?.size ?? 10);
  /** The space the block has after it anyway: body text's, a heading's style's; null where no gap gave one. */
  const usualAfter = (b: WordBlock): number | null =>
    b.k === "paragraph"
      ? b.tight === true
        ? 0
        : spacing.after
      : b.k === "heading"
        ? (space.get(b.level)?.after ?? null)
        : null;
  const blocks: WordBlock[] = [];
  const headings = new Map<HeadingLevel, Face>();
  let title: Face | null = null;
  let subtitle: Face | null = null;
  const tables: { page: number; rows: number }[] = [];
  const repeated: { page: number; text: string }[] = [];
  const breaks = pageBreaks(units, body, model);
  // The last table read as a grid, which one on the next page may go on.
  let grid: Grid | null = null;
  // The unit of its head row repeated alone, with the table's rows in the next unit of the page.
  let headAlone: Unit | null = null;
  units.forEach((u, k) => {
    const at = blocks.length;
    shapeOne(u, k);
    const columns = u.lane?.of.look ?? null;
    if (columns !== null) for (let i = at; i < blocks.length; i++) blocks[i] = { ...(blocks[i] as WordBlock), columns };
    const first = blocks[at];
    if (breaks.has(u) && first !== undefined) blocks[at] = { ...first, newPage: true };
  });
  function shapeOne(u: Unit, k: number): void {
    const own = mainFace(u.lines, face) ?? body;
    if (own === null) return;
    if (u.k === "heading") {
      const level = levels.get(u) ?? 1;
      const text = unitTokens(u.lines, 0, own, face);
      if (level === "title") title ??= own;
      else if (level === "subtitle") subtitle ??= own;
      else if (!headings.has(level)) headings.set(level, own);
      const before = overColumns(u, units[k - 1], spacing, space.get(level)?.before ?? null);
      const over = before === null ? {} : { before };
      blocks.push(typeof level === "number" ? { k: "heading", page: u.page, level, text, ...over } : { k: level, page: u.page, text });
      return;
    }
    if (u.k === "table") {
      const page = model.pages[u.page - 1];
      const last = blocks.at(-1);
      const prior = units[k - 1];
      // A table that goes on from the page before, nothing between, is one table with it.
      const over = prior?.k === "table" && (prior.page === u.page - 1 || prior === headAlone);
      const before = over && last?.k === "table" ? grid : null;
      const read = page === undefined ? null : gridOf(u.lines, page, body ?? own, face, before);
      const whole = read === null || before === null ? null : goneOn(before, read);
      grid = whole ?? read;
      if (whole !== null && read !== null && repeatsHead(before, read))
        repeated.push({ page: u.page, text: (read.look.rows[0] ?? []).map((c) => plainText(c.text)).join(" ") });
      headAlone = whole !== null && read?.look.rows.length === 1 ? u : null;
      if (grid !== null) {
        if (whole !== null && last?.k === "table") blocks[blocks.length - 1] = { ...last, ...grid.look };
        else {
          // A table has no space before of its own: the room the PDF leaves above it is the block's above.
          const above =
            last !== undefined && SPACED.has(last.k) && prior?.page === u.page
              ? aboveTable(u, spacing, grid.look.height, words(grid), usualAfter(last))
              : null;
          if (last !== undefined && above !== null) blocks[blocks.length - 1] = { ...last, after: above };
          blocks.push({ k: "table", page: u.page, ...grid.look });
        }
        return;
      }
      const { rows, stops } = tabbed(rowsOf(u.lines));
      tables.push({ page: u.page, rows: rows.length });
      for (const cells of rows) blocks.push({ k: "row", page: u.page, cells, stops });
      return;
    }
    if (u.k === "item" && u.marker !== null) {
      const text = unitTokens(u.lines, u.marker.cut, body ?? own, face);
      const place = items.get(u) ?? { list: 0, level: 0 };
      const bullet = u.marker.mark.k === "bullet";
      blocks.push({ k: "item", page: u.page, ...place, label: u.marker.text, bullet, text, gap: itemGap(u, units[k + 1]) });
      return;
    }
    const first = u.lines[0];
    const edge = first === undefined ? Infinity : columnEdge(u.among, first);
    const pieces = linesApart(u.lines, edge).map(
      (p): Paragraph => ({
        k: "paragraph",
        page: u.page,
        text: unitTokens(p.lines, 0, body ?? own, face),
        ...(p.tight ? { tight: true as const } : {}),
        ...(u.under === null ? {} : { from: u.under.at }),
      }),
    );
    const [head, ...rest] = pieces;
    const last = blocks.at(-1);
    const before = units[k - 1];
    const cut = last?.k === "paragraph" && before !== undefined && cutBy(before, u);
    const under = before?.k === "table" && last?.k === "table" && grid !== null;
    const room = under && grid !== null
      ? belowTable(u, spacing, grid.look.height, words(grid))
      : ownBefore(u, before, spacing);
    const item = last?.k === "item" && before !== undefined && cutBy(before, u);
    if (head !== undefined && (last?.k === "paragraph" || last?.k === "item") && partsWord(last, head))
      blocks[blocks.length - 1] = runOn(last, head);
    else if (head !== undefined && item && (u.under === null ? within(last.text, head.text) : goesOn({ ...head, text: last.text }, head)))
      blocks[blocks.length - 1] = runOn(last, head);
    else if (head !== undefined && cut && goesOn(last, head))
      blocks[blocks.length - 1] = { ...last, ...head, page: last.page, text: joined(last.text, head.text) };
    else if (head !== undefined) blocks.push(room === null ? head : { ...head, before: room });
    blocks.push(...rest);
  }
  /** The space an item leaves before the next where its style gives another: a list's items of one style stand close. */
  function itemGap(u: Unit, next: Unit | undefined): number | null {
    if (next?.k !== "item") return null;
    const alike = next.marker?.mark.k === u.marker?.mark.k;
    const own = next.page === u.page ? spacing.gaps.get(next) : undefined;
    // Items a drawing sets a point or two apart from each other's step are set alike.
    const usual = own !== undefined && (gapBetween === null || Math.abs(own - gapBetween) > 2) ? own : gapBetween;
    return usual === null || Math.abs(usual - (alike ? 0 : (spacing.after ?? STARTER_AFTER))) <= 1.5 ? null : Math.max(0, Math.round(usual * 2) / 2);
  }
  /** Whether the turn of a page or column may cut a paragraph in two: one type each side of it, no room left before it. */
  function cutBy(a: Unit, b: Unit): boolean {
    const [end, start] = [mainFace(a.lines, face), mainFace(b.lines, face)];
    const alike = end?.bold === start?.bold && Math.abs((end?.size ?? 0) - (start?.size ?? 0)) <= 0.5;
    return turned(a, b) && alike && !endsBefore(a, b);
  }
  const { pitch, after } = spacing;
  return { blocks, body, title, subtitle, headings, pitch, after, space, tables, lists, repeated };
}
