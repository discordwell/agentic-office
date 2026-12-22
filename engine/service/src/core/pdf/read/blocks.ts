// A page's blocks: a tagged page whose tags cover every character takes its blocks and reading order from the tag
// tree, with artifacts placed by geometry; any other page reads by layout.ts. Headers and footers, which need the
// other pages, are named afterwards by repeats.ts. A block's anchor comes from the anchors seam (PdfAnchors), by page
// and block index.
import type { EngineDoc, PdfBlockKind } from "@agentic-office/contracts";
import type { ObjRef } from "@agentic-office/types";
import { columnSets, columnsOf, type Columns } from "./columns.ts";
import { kindOf, layoutOf, LIST_MARKER, SMALL_RATIO, type PageLayout } from "./kinds.ts";
import { paragraphs, pitches, placedIn, readingParts, type Item } from "./layout.ts";
import type { LineInfo } from "./lines.ts";
import { blockElement, kindOfTag, type StructTree } from "./tagged.ts";
import { alignedTables, rowOrder, ruledTables } from "./tables.ts";

type PageObject = Awaited<ReturnType<EngineDoc["objects"]>>[number];

/** A block before its anchor: its lines in order, its kind and its tag. */
export interface RawBlock {
  readonly lines: readonly LineInfo[];
  readonly kind: PdfBlockKind;
  readonly tag: string | null;
  readonly text: string;
}

const join = (lines: readonly LineInfo[]): string =>
  lines
    .map((l) => l.text.trim())
    .filter((t) => t !== "")
    .join(" ");

/** The most common font size of some lines, by characters; null for none. */
function commonSize(lines: readonly LineInfo[]): number | null {
  const counts = new Map<number, number>();
  for (const l of lines) counts.set(l.size, (counts.get(l.size) ?? 0) + l.text.length);
  return [...counts].sort((a, b) => b[1] - a[1])[0]?.[0] ?? null;
}

/** Lines of one size that are text and no headings: one of them ends a sentence, or there are more than a title has. */
const reads = (lines: readonly LineInfo[]): boolean =>
  lines.length >= 4 || lines.some((l) => /\p{Ll}[.]["'”’)]*$/u.test(l.text.trim()));

/**
 * The most common font size of the visible text, by characters: a document's, so a page of fine print reads true. Text
 * set larger than the tables that hold most of its letters is the body all the same, and no heading of theirs.
 */
export function bodySize(pages: readonly TabledPage[]): number {
  const seen = (lines: readonly LineInfo[]): readonly LineInfo[] => {
    const visible = lines.filter((l) => !l.invisible);
    return visible.length > 0 ? visible : lines;
  };
  const all = commonSize(seen(pages.flatMap((p) => p.page.lines))) ?? 10;
  const free = seen(pages.flatMap((p) => p.page.lines.filter((l) => !p.inTable.has(l))));
  const own = commonSize(free);
  return own !== null && own > all && reads(free.filter((l) => l.size === own)) ? own : all;
}

const box = (ls: readonly LineInfo[]): Item["rect"] => ({
  x0: Math.min(...ls.map((l) => l.rect.x0)),
  top: Math.min(...ls.map((l) => l.rect.top)),
  x1: Math.max(...ls.map((l) => l.rect.x1)),
  bottom: Math.max(...ls.map((l) => l.rect.bottom)),
});

const topDown = (a: LineInfo, b: LineInfo): number =>
  a.rect.top - b.rect.top || a.rect.x0 - b.rect.x0;

/**
 * The lines of each form XObject that draws only small print: a stamp or a seal, one block whatever its sizes and
 * weights. A form that draws body text, as when a writer wraps a whole page in one, is no stamp.
 */
function stamps(
  lines: readonly LineInfo[],
  objects: readonly PageObject[],
  body: number,
): LineInfo[][] {
  const forms = new Set(objects.flatMap((o) => (o.kind === "form" ? [o.index] : [])));
  const byForm = new Map<number, LineInfo[]>();
  for (const l of lines)
    for (const obj of new Set(l.chars.map((p) => p.c.obj)))
      if (forms.has(obj)) byForm.set(obj, [...(byForm.get(obj) ?? []), l]);
  return [...byForm].flatMap(([obj, ls]) =>
    ls.length > 1 &&
    ls.every((l) => l.size < SMALL_RATIO * body && l.chars.every((p) => p.c.obj === obj))
      ? [[...ls].sort(topDown)]
      : [],
  );
}

/** Lines, each an item, after what is placed `whole`. */
const itemsOf = (lines: readonly LineInfo[], whole: readonly (readonly LineInfo[])[]): Item[] => [
  ...whole.map((ls) => ({ rect: box(ls), lines: ls, whole: true })),
  ...lines.map((l) => ({ rect: l.rect, lines: [l], whole: false })),
];

function geometric(
  lines: readonly LineInfo[],
  objects: readonly PageObject[],
  layout: PageLayout,
  tables: readonly (readonly LineInfo[])[],
  known: readonly Columns[],
): RawBlock[] {
  const inTable = new Set(tables.flat());
  const free = lines.filter((l) => !inTable.has(l));
  const sealed = stamps(free, objects, layout.body);
  const inStamp = new Set(sealed.flat());
  const items = itemsOf(free.filter((l) => !inStamp.has(l)), [...tables.map(rowOrder), ...sealed]);
  const column = { width: layout.mainX1 - layout.mainX0, body: layout.body };
  const pitch = pitches(lines);
  return readingParts(items, layout.body, known).flatMap((part) => paragraphs(part, pitch, column)).map((ls) => {
    const text = join(ls);
    const table = ls.length > 0 && ls.every((l) => inTable.has(l));
    return {
      lines: ls,
      kind: table ? "table" : kindOf({ lines: ls, text, layout }),
      tag: null,
      text,
    };
  });
}

/** Each line's block element when every character is tagged or an artifact; null when the tags do not cover the page. */
function taggedLines(
  lines: readonly LineInfo[],
  tree: StructTree,
  page: ObjRef,
): Map<LineInfo, number | null> | null {
  const mcids = tree.byPage.get(page);
  if (mcids === undefined || mcids.size === 0) return null;
  const out = new Map<LineInfo, number | null>();
  for (const line of lines) {
    const votes = new Map<number, number>();
    let artifacts = 0;
    for (const p of line.chars) {
      const element = p.c.mcid >= 0 ? mcids.get(p.c.mcid) : undefined;
      const block = element === undefined ? null : blockElement(tree, element);
      if (block !== null) votes.set(block, (votes.get(block) ?? 0) + 1);
      else if (p.c.artifact) artifacts++;
      else return null;
    }
    const best = [...votes].sort((a, b) => b[1] - a[1])[0];
    out.set(line, best === undefined || artifacts > best[1] ? null : best[0]);
  }
  return out;
}

/**
 * One element's lines, top to bottom; where some stand beside others with a gutter between, as those of a paragraph
 * the end of a column cuts, in the order the file draws them.
 */
function inOrder(lines: readonly LineInfo[]): LineInfo[] {
  const across = lines.filter((l) => l.dir === 0);
  const [left, right] = [Math.min(...across.map((l) => l.rect.x1)), Math.max(...across.map((l) => l.rect.x0))];
  const beside = across.some((a) => a.rect.x0 > left + a.size) && across.every((l) => l.rect.x1 < right || l.rect.x0 > left);
  const drawn = (l: LineInfo): number => Math.min(...l.chars.map((p) => p.i));
  return beside ? [...lines].sort((a, b) => drawn(a) - drawn(b)) : [...lines];
}

const STRUCTURAL = new Set(["list_item", "table", "caption"]);

/**
 * A sentence the tags break in two, set in one style, whose second part runs on in lower case within two lines:
 * "Der Schweizerische Bundesrat" then "verordnet:" read as one block. A list marker ("c)") starts its own.
 */
const runsOn = (a: LineInfo | undefined, b: LineInfo | undefined): boolean =>
  a !== undefined &&
  b !== undefined &&
  a.dir === 0 &&
  b.dir === 0 &&
  Math.abs(a.size - b.size) < 0.5 &&
  a.bold === b.bold &&
  a.italic === b.italic &&
  Math.abs(a.rect.x0 - b.rect.x0) <= a.size &&
  b.base > a.base &&
  b.base - a.base <= 2 * a.size &&
  !/[.:;!?]$/u.test(a.text.trim()) &&
  /^\p{Ll}/u.test(b.text.trim()) &&
  !LIST_MARKER.test(`${b.text.trim()} `);

/**
 * Tag order and grouping, the tag's kind where it says list item, table or caption, and the print's kind elsewhere:
 * writers tag a title or a numbered paragraph by its style, and their style names say little. A table reads row by
 * row.
 */
function tagged(
  lines: readonly LineInfo[],
  byLine: ReadonlyMap<LineInfo, number | null>,
  tree: StructTree,
  layout: PageLayout,
  rest: (artifacts: readonly LineInfo[]) => RawBlock[],
): RawBlock[] {
  const groups = new Map<number, LineInfo[]>();
  for (const line of [...lines].sort(topDown)) {
    const e = byLine.get(line);
    if (e !== null && e !== undefined) groups.set(e, [...(groups.get(e) ?? []), line]);
  }
  const printed = (ls: readonly LineInfo[], tag: string): RawBlock => {
    const text = join(ls);
    return { lines: ls, kind: kindOf({ lines: ls, text, layout }), tag, text };
  };
  const fromTags: RawBlock[] = [];
  const ordered = [...groups].sort(
    (a, b) => (tree.elements[a[0]]?.order ?? 0) - (tree.elements[b[0]]?.order ?? 0),
  );
  for (const [e, own] of ordered) {
    const type = tree.elements[e]?.type ?? "";
    const byTag = kindOfTag(type);
    const ls = byTag === "table" ? own : inOrder(own);
    const prev = fromTags.at(-1);
    const prevTag = prev?.tag ?? "";
    if (byTag === "table") {
      const rows = rowOrder(ls);
      fromTags.push({ lines: rows, kind: "table", tag: type, text: join(rows) });
    } else if (STRUCTURAL.has(byTag))
      fromTags.push({ lines: ls, kind: byTag, tag: type, text: join(ls) });
    else if (
      prev !== undefined &&
      !STRUCTURAL.has(kindOfTag(prevTag)) &&
      runsOn(prev.lines.at(-1), ls[0])
    )
      fromTags[fromTags.length - 1] = printed([...prev.lines, ...ls], prevTag);
    else fromTags.push(printed(ls, type));
  }
  const artifacts = rest(lines.filter((l) => byLine.get(l) === null));
  const topOf = (b: RawBlock): number => Math.min(...b.lines.map((l) => l.rect.top));
  const firstTop = Math.min(...fromTags.map(topOf));
  return [
    ...artifacts.filter((b) => topOf(b) < firstTop),
    ...fromTags,
    ...artifacts.filter((b) => topOf(b) >= firstTop),
  ];
}

/** The second block starts within a line under the first's last line, in its column. */
function follows(a: RawBlock, b: RawBlock): boolean {
  const last = a.lines.at(-1);
  const first = b.lines[0];
  if (last === undefined || first === undefined) return false;
  const gap = first.rect.top - last.rect.bottom;
  const [ea, eb] = [box(a.lines), box(b.lines)];
  return gap >= -1 && gap <= last.size && Math.min(ea.x1, eb.x1) > Math.max(ea.x0, eb.x0);
}

/**
 * Small print set under a heading, in its column, is that heading's text, as a law's legislative history is: notes,
 * footnotes and stamps have no heading of their own.
 */
function underHeadings(blocks: readonly RawBlock[]): RawBlock[] {
  const out: RawBlock[] = [];
  let lead: RawBlock | undefined;
  for (const b of blocks) {
    const promote = b.kind === "other" && lead !== undefined && follows(lead, b);
    const next: RawBlock = promote ? { ...b, kind: "paragraph" } : b;
    out.push(next);
    lead = promote || next.kind === "heading" ? next : undefined;
  }
  return out;
}

export interface PageText {
  readonly lines: readonly LineInfo[];
  readonly objects: readonly PageObject[];
  readonly ref: ObjRef;
  /** The page's height as displayed. */
  readonly height: number;
}
export interface RawPage {
  readonly blocks: readonly RawBlock[];
  readonly layout: PageLayout;
  readonly height: number;
}

/** A page with its tables found: by its tags where they cover it, else as its lines stand. */
export interface TabledPage {
  readonly page: PageText;
  /** Each line's element, for a page read by its tags; null for another. */
  readonly byLine: ReadonlyMap<LineInfo, number | null> | null;
  /** The tables no tag names, each its lines: the whole page's, or its artifacts'. */
  readonly tables: readonly (readonly LineInfo[])[];
  readonly inTable: ReadonlySet<LineInfo>;
}

/** The columns a document's pages set their text in. */
export function columnsIn(pages: readonly (readonly LineInfo[])[]): Columns[] {
  const body = commonSize(pages.flat()) ?? 10;
  return columnsOf(pages.map((lines) => placedIn(itemsOf(lines, []), body)), body);
}

/** The lines a table of aligned text may stand in: each column of running text its own, and what stands in none. */
function regions(lines: readonly LineInfo[], grids: readonly (readonly LineInfo[])[], known: readonly Columns[]): LineInfo[][] {
  const body = commonSize(lines) ?? 10;
  const columns = columnSets(placedIn(itemsOf(lines, grids), body), body, known).flatMap((s) =>
    s.columns.map((c) => c.flatMap((i) => (i.of.whole ? [] : i.of.lines))),
  );
  const held = new Set(columns.flat());
  return [...columns, lines.filter((l) => !held.has(l))];
}

export function tabled(page: PageText, tree: StructTree | null, known: readonly Columns[]): TabledPage {
  const tags = tree === null ? null : taggedLines(page.lines, tree, page.ref);
  const byLine = tags !== null && [...tags.values()].some((e) => e !== null) ? tags : null;
  const own = byLine === null ? page.lines : page.lines.filter((l) => byLine.get(l) === null);
  const grids = ruledTables(own, page.objects);
  const ruled = new Set(grids.flat());
  const free = own.filter((l) => !ruled.has(l));
  const tables = [...grids, ...regions(free, grids, known).flatMap((r) => alignedTables(r, page.objects))];
  const isTable = (l: LineInfo): boolean => {
    const e = byLine?.get(l);
    return e !== null && e !== undefined && kindOfTag(tree?.elements[e]?.type ?? "") === "table";
  };
  return { page, byLine, tables, inTable: new Set([...tables.flat(), ...page.lines.filter(isTable)]) };
}

/** What reading a page takes from the whole document: its usual size and the columns its pages show. */
export interface DocumentLook {
  readonly body: number;
  readonly known: readonly Columns[];
}

/** The page's blocks in reading order, before headers and footers are named. */
export function rawBlocks({ page, byLine, tables }: TabledPage, tree: StructTree | null, { body, known }: DocumentLook): RawPage {
  const layout = layoutOf(page.lines, body);
  const geo = (ls: readonly LineInfo[]): RawBlock[] => geometric(ls, page.objects, layout, tables, known);
  const blocks = tree !== null && byLine !== null ? tagged(page.lines, byLine, tree, layout, geo) : geo(page.lines);
  return { blocks: underHeadings(blocks), layout, height: page.height };
}
