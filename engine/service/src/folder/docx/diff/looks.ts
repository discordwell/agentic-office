// One line's own look: styles.md's words written in a line's [ ], read off the line as typed numbers are, and saved
// as set_paragraph on that paragraph alone. A table's line takes a
// table style, "kept on one page", every row but the last kept with the next, "last rows kept", the row before the last
// kept with the last alone, "rows not split", "header row", its first row repeated on each page, "no lines", no border
// whatever its style draws, "rows 143.5 mm", every row's height, and "cells …" words, every cell's paragraph spaced, so
// a table can be kept whole or end on two rows, and spaced from the text around it (parse/table-words.ts).
import type { FolderBase, FolderChange, LineFaces } from "@agentic-office/contracts/folder";
import type { AnchorId, DocOp, RowHeight, SetParagraph, SetTable } from "@agentic-office/types";
import {
  gutterOf,
  heightOf,
  isFaceWord,
  tableWidthOf,
  widthsOf,
} from "@agentic-office/contracts/marks";
import { ALL, CELLS, isTableLook, LINES, TABLE_LOOK, tableWord } from "../parse/table-words.ts";
import { ownLookFields } from "./own-look.ts";
import { isNewTableLine } from "./apart.ts";
import type { BaseView } from "./base.ts";
import { keptWith } from "../../../core/kept.ts";
import { newFaceOps } from "./faces.ts";
import { likeWords, newMarkOps, wordless } from "./mark-look.ts";
import { rowsOfTable } from "../plan/ops.ts";
import { SECTION_LINE } from "../parse/line.ts";
import type { StyleTaken } from "./block.ts";
import { rowsOf, spacingWord, STYLES_FILE, stylesText, styleSpacing, type Written } from "./styles.ts";
import { isOwn, type Entry, type Seq } from "./seq.ts";
import { textAt } from "./row-new.ts";

type OwnFields = Omit<SetParagraph, "op" | "anchor" | "toStyle" | "font" | "size">;
/** A set_paragraph's fields, those the words wrote. */
export type LookFields = { readonly [K in keyof OwnFields]: NonNullable<OwnFields[K]> };

/** What a line's look words ask for: its own paragraph's look, or a table's style, rows kept and cells spaced. */
export interface LineLook {
  readonly para: LookFields | null;
  readonly kept: boolean;
  /** "last rows kept": the row before the last keeps with the last, and no row before it with the next. */
  readonly last: boolean;
  readonly cells: LookFields | null;
  /** A table style named on a table's line, as [Table Grid]. */
  readonly style: string | null;
  /** "header row": the table's first row repeats at the top of each page it runs onto. */
  readonly header: boolean;
  /** "no header row": the table's first row is a row like the others. */
  readonly unheaded: boolean;
  /** A table's grid columns' widths in points, as [widths 120 pt, 216 pt]. */
  readonly widths: readonly number[] | null;
  /** A table's whole width, as [width 450 pt] or [width 100%]. */
  readonly width: { readonly points: number } | { readonly percent: number } | null;
  /** "fixed columns": the columns keep their widths whatever their words. */
  readonly fixed: boolean;
  /** "rows 143.5 mm": every row's height. */
  readonly rows: RowHeight | null;
  /** The words as written, for the save's result. */
  readonly words: readonly string[];
}

export { ALL };
export const KEPT: typeof TABLE_LOOK.kept = TABLE_LOOK.kept;
export const LAST: typeof TABLE_LOOK.last = TABLE_LOOK.last;
export const HEADER: typeof TABLE_LOOK.header = TABLE_LOOK.header;
const { whole: WHOLE, noHeader: NO_HEADER, fixed: FIXED, noLines: NO_LINES } = TABLE_LOOK;

function fieldsOf(w: Written): LookFields | null {
  const out: { -readonly [K in keyof LookFields]: LookFields[K] } = {};
  if (w.before !== undefined) out.spaceBefore = w.before;
  if (w.after !== undefined) out.spaceAfter = w.after;
  if (w.line !== undefined) out.lineSpacing = w.line;
  if (w.keep !== undefined) out.keepWithNext = w.keep;
  if (w.pageBreak !== undefined) out.pageBreakBefore = w.pageBreak;
  if (w.lines !== undefined) out.keepLines = w.lines;
  if (w.align !== undefined) out.align = w.align;
  if (w.border !== undefined) {
    out.border = w.border;
    if (w.border !== "none" && w.color !== undefined && w.color !== "AUTO")
      out.borderColor = w.color;
  }
  if (w.shade !== undefined) out.shade = w.shade;
  return Object.keys(out).length === 0 ? null : out;
}

/** What a text line's [ ] words ask of its paragraph's look; null for nothing. */
export const metaLook = (meta: readonly string[]): LookFields | null =>
  readLook(meta, false).look?.para ?? null;

/** The meta of a line less its look words, and the look they ask for; null when it holds none. `table`: a table's line. */
export function readLook(
  meta: readonly string[],
  table: boolean,
): { readonly meta: readonly string[]; readonly look: LineLook | null } {
  const own: Written = {};
  const cells: Written = {};
  let kept = false;
  const words: string[] = [];
  const said = table ? meta.map(tableWord) : meta;
  const rest = said.filter((m) => {
    const look = table
      ? (isTableLook(m) || tableWidthOf(m) !== null) &&
        (!m.startsWith(CELLS) || spacingWord(m.slice(CELLS.length), cells))
      : spacingWord(m, own);
    if (table && m === KEPT) kept = true;
    if (look) words.push(m);
    return !look;
  });
  // On a table's line, a word that is no look word names its table style; its cells' face words name none.
  const style = table ? (rest.filter((m) => !isFaceWord(m)).at(-1) ?? null) : null;
  if (words.length === 0 && style === null) return { meta, look: null };
  const header = table && words.includes(HEADER);
  const widths = words.map(widthsOf).find((x) => x !== null) ?? null;
  const look = {
    para: fieldsOf(own),
    kept,
    last: table && words.includes(LAST),
    cells: fieldsOf(cells),
    words,
    style,
    header,
    unheaded: table && words.includes(NO_HEADER),
    widths,
    width: words.map(tableWidthOf).find((x) => x !== null) ?? null,
    fixed: table && words.includes(FIXED),
    rows: words.map((w) => heightOf(w, "rows")).find((h) => h !== null) ?? null,
  };
  return { meta: table ? [] : rest, look };
}

/** By the words themselves, which a line keeps from save to save. */
const lookBy = keptWith<ReturnType<typeof readLook>>();
/**
 * Each line's look words read onto its entry. A table's line is left with none, before any step reads its [ ] as a
 * style; a text line keeps them, which no style tag reads (block.ts tagOf), so a line to write instead keeps its look.
 */
export function readLooks(seq: Pick<Seq, "entries">): void {
  for (const e of seq.entries) {
    if (e.refused || (e.line.kind !== "block" && e.line.kind !== "fixed")) continue;
    // A section break's [ ] is its page setup, which diff/sections.ts reads; a new table's, table-line.ts.
    const { meta = [] } = e.line;
    if (meta.length === 0 || (e.line.kind === "fixed" && (SECTION_LINE.test(e.line.raw) || isNewTableLine(e)))) continue;
    const r = lookBy(meta, [e.line.kind], () => readLook(meta, e.line.kind === "fixed"));
    if (r.look === null) continue;
    if (e.line.kind === "fixed") {
      e.readOwn = isOwn(e);
      e.line = { ...e.line, meta: r.meta };
    }
    e.look = r.look;
  }
}

const set = (anchor: AnchorId, f: OwnFields): SetParagraph => ({
  op: "set_paragraph",
  anchor,
  ...f,
});

/** The words a table's base line showed, those in effect (render/table-look.ts). */
const shownOn = (e: Entry): readonly string[] => {
  const base = e.base?.line;
  return base?.kind === "fixed" ? (readLook(base.meta ?? [], true).look?.words ?? []) : [];
};

/**
 * A table's look as operations on its cells' paragraphs: each row kept with the next as the keep words the line shows
 * now ask, where the base line's (`was`) kept it otherwise, so a keep word taken off takes its keep off; cells spaced.
 * `headed`: a direct save makes the first row a header row, which keeps with the row under it as a new table's does
 * (core/revisions/write/table-insertion.ts), so it ends no page alone; a tracked one marks the row alone, not each of
 * its cells too.
 */
function tableOps(
  view: BaseView,
  table: AnchorId,
  look: LineLook | null,
  was: readonly string[],
  now: readonly string[],
  headed: boolean,
): DocOp[] {
  const rows = rowsOfTable(view.base, table);
  const n = rows.length;
  const keeps = (words: readonly string[], k: number): boolean =>
    words.includes(ALL) ||
    (words.includes(KEPT) && k < n - 1) ||
    (words.includes(LAST) && k === n - 2);
  // The keep this turn's save gave the table is all its line shows (table-keep.ts): a line put back without it is the
  // revert of the change it went with, which takes it.
  const off = view.keptNow?.has(table) !== true;
  // A keep taken off takes off the paragraphs' own keeps only: a heading whose style keeps with next keeps so, and no
  // w:val 0 is left behind.
  const rowKeep = (k: number): { keepWithNext?: true | null } => {
    if (headed && k === 0 && n > 1) return { keepWithNext: true };
    return keeps(now, k) === keeps(was, k) || (!keeps(now, k) && !off)
      ? {}
      : { keepWithNext: keeps(now, k) ? true : null };
  };
  // A cell's paragraphs, not a table its cell holds.
  return rows.flatMap((r, k) =>
    r.cells.flat().flatMap((a) => {
      const f = { ...look?.cells, ...rowKeep(k) };
      return Object.keys(f).length === 0 || textAt(view, a) === null ? [] : [set(a, f)];
    }),
  );
}

/**
 * A table line's look words the base line did not show: those its line shows are in effect (render/table-look.ts),
 * and a style the table has already is no change.
 */
function added(e: Entry, look: LineLook): LineLook | null {
  const shown = shownOn(e);
  const b = e.base?.block;
  const had = b !== undefined && "style" in b ? b.style.toLowerCase() : null;
  const style = look.style === null || look.style.toLowerCase() === had ? [] : [look.style];
  return readLook([...look.words.filter((w) => !shown.includes(w)), ...style], true).look;
}

/** What this save's words on a table's line give each of its cells' paragraphs, [cells 6 pt after]; null for none. */
export const cellsLook = (e: Entry | undefined): LookFields | null =>
  e?.look === undefined ? null : (added(e, e.look)?.cells ?? null);

const metaOf = (line: Entry["line"] | undefined): readonly string[] =>
  line?.kind === "block" ? line.meta : [];

/** The widths a table's line asks for, a column its line shows as the base line did kept (null), as set_table takes them. */
function widthsAsked(e: Entry, fresh: LineLook): { widths?: (number | null)[] } {
  const now = fresh.widths;
  if (now === null) return {};
  const base = e.base?.line;
  const was = (base?.kind === "fixed" ? readLook(base.meta ?? [], true).look?.widths : null) ?? [];
  return { widths: now.map((x, k) => (was.length === now.length && was[k] === x ? null : x)) };
}

/**
 * The whole width, fixed columns and gutter a table's line asks for against its base line's: a word new or changed sets
 * it, a word taken off makes the table as wide as its columns, its columns fit their words, or its sides its style's.
 */
function laidAsked(
  was: readonly string[],
  now: readonly string[],
): Pick<SetTable, "width" | "fixedColumns" | "gutter"> {
  const widthIn = (ws: readonly string[]) => ws.map(tableWidthOf).find((x) => x !== null) ?? null;
  const [a, b] = [widthIn(was), widthIn(now)];
  const width = JSON.stringify(a) === JSON.stringify(b) ? {} : { width: b };
  const fixed =
    was.includes(FIXED) === now.includes(FIXED) ? {} : { fixedColumns: now.includes(FIXED) };
  const gutterIn = (ws: readonly string[]) => ws.map(gutterOf).find((x) => x !== null) ?? null;
  const [g, h] = [gutterIn(was), gutterIn(now)];
  return { ...width, ...fixed, ...(g === h ? {} : { gutter: h }) };
}

/**
 * The borders a table's line asks for: none where it says no lines new, or beside a new style, which takes the table's
 * own borders off; the style's where the word is taken off a table that keeps its style, or light lines where the line
 * says lines in its place, as the style may draw none.
 */
function linesAsked(
  was: readonly string[],
  now: readonly string[],
  style: string | null,
): Pick<SetTable, "borders"> {
  const [had, has] = [was.includes(NO_LINES), now.includes(NO_LINES)];
  if (has) return had && style === null ? {} : { borders: "none" };
  if (!had || style !== null) return {};
  return { borders: now.includes(LINES) ? "light" : "style" };
}

/** Whether a row may split over two pages: not where "rows not split" is new on the line; again where it is taken off. */
const splitAsked = (
  was: readonly string[],
  now: readonly string[],
): Pick<SetTable, "breakAcrossPages"> =>
  was.includes(WHOLE) === now.includes(WHOLE) ? {} : { breakAcrossPages: !now.includes(WHOLE) };

/** A paragraph look no word changes: no space, single lines, left, no border, no fill. */
const PLAIN: Written = {
  before: 0,
  after: 0,
  line: 1,
  keep: false,
  pageBreak: false,
  lines: false,
  align: "left",
  border: "none",
  shade: "none",
};

/**
 * The looks a save's styles.md changes on a style's line, by the field of a paragraph's own: a style's look may be the
 * one it is based on's, so a change on any line counts for every style.
 */
export const movedLooks = (base: FolderBase, text: string | undefined): ReadonlySet<string> =>
  movedBy(base.files.find((f) => f.path === STYLES_FILE) ?? base, [text], () => movedIn(base, text));
const movedBy = keptWith<ReadonlySet<string>>();

function movedIn(base: FolderBase, text: string | undefined): ReadonlySet<string> {
  const had = text === undefined ? [] : rowsOf(stylesText(base));
  const rows = rowsOf(text ?? "");
  const moved = new Set<string>();
  for (const row of had) {
    const now = rows.find((r) => r.key === row.key && r.style === row.style);
    const [a, b] = [fieldsOf(row.spacing) ?? {}, fieldsOf(now?.spacing ?? row.spacing) ?? {}];
    for (const k of new Set([...Object.keys(a), ...Object.keys(b)]) as Set<keyof LookFields>)
      if (JSON.stringify(a[k]) !== JSON.stringify(b[k])) moved.add(k);
  }
  return moved;
}

/** The space before and after, whose own value goes with its word on a list's item: its style may show none between its items. */
const SPACE: ReadonlySet<keyof LookFields> = new Set(["spaceBefore", "spaceAfter"]);

/**
 * What a text line's look words change from its base line's: a word new or changed sets its value. A word taken off
 * gives the paragraph its style's look, since the line shows only what differs: its own goes (null) where the save
 * gives the line another style or changes that look on a line of styles.md, as the value to write by hand would be
 * the old one; else the style's value, as styles.md says it.
 */
function paraChange(view: BaseView, e: Entry, style: string, restyled: boolean): OwnFields {
  const base = readLook(metaOf(e.base?.line), false).look?.para ?? {};
  const now = e.look?.para ?? {};
  // Read only where a look word was taken off: styles.md is read whole for it.
  const styled = (k: keyof LookFields): LookFields[keyof LookFields] =>
    (fieldsOf({ ...PLAIN, ...styleSpacing(view.base, style) }) ?? {})[k];
  const follows = (k: keyof LookFields): boolean =>
    (k !== "borderColor" && (restyled || view.movedLooks?.has(k) === true)) ||
    (SPACE.has(k) && e.base?.block.kind === "list_item");
  const out: { -readonly [K in keyof OwnFields]: OwnFields[K] } = {};
  const keys = new Set([...Object.keys(base), ...Object.keys(now)]) as Set<keyof LookFields>;
  for (const k of keys) {
    const value = k in now ? now[k] : follows(k) ? null : styled(k);
    if (value !== undefined && JSON.stringify(value) !== JSON.stringify(base[k]))
      Object.assign(out, { [k]: value });
  }
  // A border's colour taken off its word: the border is written again, in the text's colour, as the word alone asks.
  const { border } = now;
  const uncoloured = base.borderColor !== undefined && now.borderColor === undefined;
  if (uncoloured && border !== undefined && border === base.border) out.border = border;
  return out;
}

/**
 * The change an entry's look asks for, on the block it is; null for none. A new line's goes on its insert (walk.ts).
 * `taken`: the style the save gives the line, null where it keeps its own.
 */
export function lookChange(
  view: BaseView,
  e: Entry,
  taken: StyleTaken | null,
): FolderChange | null {
  const b = e.base?.block;
  if (b === undefined) return null;
  if (b.kind !== "table") {
    const fields = {
      ...("style" in b ? paraChange(view, e, b.style, taken !== null) : {}),
      ...ownLookFields(metaOf(e.base?.line), metaOf(e.line)),
    };
    if (Object.keys(fields).length === 0) return null;
    const own = "style" in b ? { style: b.style } : {};
    const style = taken ?? own;
    return { c: "format", anchor: b.anchor, at: e.line.at, ops: [set(b.anchor, fields)], ...style };
  }
  const fresh = e.look === undefined ? null : added(e, e.look);
  // A table whose first row repeats shows it in its ⟦table⟧ line, so the word asks for nothing there.
  const header =
    fresh?.header === true && !b.headerRow
      ? true
      : fresh?.unheaded === true && b.headerRow
        ? false
        : null;
  const [was, now] = [shownOn(e), e.look?.words ?? []];
  const laid = {
    ...laidAsked(was, now),
    ...linesAsked(was, now, fresh?.style ?? null),
    ...splitAsked(was, now),
  };
  const styled: DocOp[] =
    (fresh !== null &&
      (fresh.style !== null ||
        header !== null ||
        fresh.widths !== null ||
        fresh.rows !== null)) ||
    Object.keys(laid).length > 0
      ? [
          {
            op: "set_table",
            anchor: b.anchor,
            ...(fresh === null || fresh.style === null ? {} : { tableStyle: fresh.style }),
            ...(fresh === null || fresh.rows === null ? {} : { rowHeight: fresh.rows }),
            ...(header === null ? {} : { headerRow: header }),
            ...(fresh === null ? {} : widthsAsked(e, fresh)),
            ...laid,
          },
        ]
      : [];
  const headed = header === true && view.tracked !== true;
  const ops: DocOp[] = [...styled, ...tableOps(view, b.anchor, fresh, was, now, headed)];
  const cells = view.tracked === true ? "last" : "first";
  return ops.length === 0 ? null : { c: "format", anchor: b.anchor, at: e.line.at, ops, cells };
}

/** The faces of the line a new block copies, and whether a number stands before its words. */
interface LikeFaces {
  readonly faces?: LineFaces | undefined;
  readonly numbered?: boolean;
}
export function likeFaces(view: BaseView, like: AnchorId | null): LikeFaces {
  if (like === null) return {};
  const block = view.entries.get(like)?.block;
  const numbered = block !== undefined && "list" in block && (block.list?.label ?? null) !== null;
  return { faces: view.base.faces?.get(like), numbered };
}

/**
 * A new line's look on the block its insert makes, "@j": its paragraph's, its indent and tab words', then its words'
 * faces and its number's; `under`: the space before that a table above it asks (after-table.ts), 0 for none; `like`: the
 * faces of the line its block copies, and whether that one draws a number.
 */
export function newLookOps(e: Entry, j: number, under = 0, like: LikeFaces = {}): DocOp[] {
  const para = {
    ...(under > 0 ? { spaceBefore: under } : {}),
    ...e.look?.para,
    ...ownLookFields([], metaOf(e.line)),
  };
  const self = `@${j}` as AnchorId;
  const line = e.line.kind === "block" ? e.line : null;
  const empty = line !== null && wordless(line);
  return [
    ...(Object.keys(para).length === 0 ? [] : [set(self, para)]),
    ...(line === null || empty ? [] : newFaceOps(line.meta, line.text, j, likeWords(like.faces))),
    ...(line !== null && (empty || like.numbered === true || line.marker?.m === "item")
      ? newMarkOps(self, line, like.faces)
      : []),
  ];
}
