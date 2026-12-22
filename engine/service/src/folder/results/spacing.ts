// A paragraph format as a result line says it, and a styles.md line's, which names its style.
import type { Applied } from "@agentic-office/contracts";
import type { FolderBase, FolderChange } from "@agentic-office/contracts/folder";
import type { DocOp, RowHeight, SetParagraph, SetTable } from "@agentic-office/types";
import { heightWord, paraLookWords } from "@agentic-office/contracts/marks";
import { fontsSet } from "./face-words.ts";
import { andList } from "@agentic-office/contracts/pdf-view";
import { plural } from "@agentic-office/contracts/view";
import { STYLES_FILE } from "../docx/diff/index.ts";
import { BORDER_WORDS } from "../docx/render/look-words.ts";

/** "Georgia, 14 pt, colour 1F3864, bold, lang en-US": a style's face as a result line says it. */
function faceWords(op: SetParagraph): (string | null)[] {
  const on = (v: boolean | undefined, word: string): string | null =>
    v === undefined ? null : v ? word : `not ${word}`;
  return [
    ...fontsSet(op),
    op.size === undefined ? null : `${op.size} pt`,
    op.color === undefined ? null : `colour ${op.color}`,
    on(op.bold, "bold"),
    on(op.italic, "italic"),
    op.language === undefined
      ? null
      : op.language === null
        ? "its own language taken off"
        : `lang ${op.language}`,
  ];
}

/** A paragraph's own indent and tab stops set or taken off, in the line's words. */
function ownWords(op: SetParagraph): string[] {
  const indent =
    op.indent === undefined ? [] : op.indent === null ? ["its own indent taken off"] : [];
  const tabs =
    op.tabs === undefined ? [] : (op.tabs ?? []).length === 0 ? ["its tab stops taken off"] : [];
  // An indent set to none prints no look word: say it.
  const none =
    op.indent !== undefined && op.indent !== null && paraLookWords(op.indent, []).length === 0
      ? ["no indent"]
      : [];
  return [...indent, ...tabs, ...none, ...paraLookWords(op.indent ?? null, op.tabs ?? [])];
}

/** The space words of a look, each with the field of a set_paragraph that writes it. */
const SPACE_WORDS = [
  { word: / pt before$/u, field: "spaceBefore", said: (v: number) => `${v} pt before` },
  { word: / pt after$/u, field: "spaceAfter", said: (v: number) => `${v} pt after` },
  { word: /^line /u, field: "lineSpacing", said: (v: number) => `line ${v}` },
] as const;

/** The look words a new line has from the line it copies, its space as `op`, which the save writes on it, sets it. */
export function lookAsSet(look: readonly string[], op: DocOp | undefined): string[] {
  if (op?.op !== "set_paragraph") return [...look];
  return look.map((w) => {
    const space = SPACE_WORDS.find((s) => s.word.test(w));
    const v = space === undefined ? undefined : op[space.field];
    return space === undefined || typeof v !== "number" ? w : space.said(v);
  });
}

/** Each look of a paragraph's own a save may take off, as a result line names it. */
const OWN_LOOKS = {
  spaceBefore: "space before",
  spaceAfter: "space after",
  lineSpacing: "line spacing",
  keepWithNext: "keep with next",
  keepLines: "keep lines together",
  align: "alignment",
  pageBreakBefore: "page break before",
  border: "border",
  shade: "shading",
} as const;

/** "its own alignment and space after taken off, so it follows the Title style": the looks a format takes off. */
function offWords(op: SetParagraph, style: string | undefined): string[] {
  const off = (Object.keys(OWN_LOOKS) as (keyof typeof OWN_LOOKS)[]).filter((k) => op[k] === null);
  const names = off.map((k) => OWN_LOOKS[k]);
  const follows = style === undefined ? "its style" : `the ${style} style`;
  return names.length === 0 ? [] : [`its own ${andList(names)} taken off, so it follows ${follows}`];
}

/**
 * "style spaced: 8 pt after, line 1.15": a paragraph format as a result line says it. `style`: the one the paragraph
 * has after the save.
 */
export function spacingWords(op: SetParagraph, style?: string): string {
  const face = faceWords(op).filter((w): w is string => w !== null);
  const say = <T>(v: T | null | undefined, words: (v: T) => string): string | null =>
    v === undefined || v === null ? null : words(v);
  const said = [
    ...face,
    say(op.spaceBefore, (v) => `${v} pt before`),
    say(op.spaceAfter, (v) => `${v} pt after`),
    say(op.lineSpacing, (v) => `line ${v}`),
    say(op.keepWithNext, (v) => (v ? "keep with next" : "not kept with next")),
    say(op.keepLines, (v) => (v ? "keep lines together" : "lines not kept together")),
    say(op.align, (v) => `aligned ${v}`),
    say(op.pageBreakBefore, (v) => (v ? "page break before" : "no page break before")),
    say(
      op.border,
      (v) =>
        `${BORDER_WORDS[v] ?? "no border"}${op.borderColor === undefined ? "" : ` in ${op.borderColor}`}`,
    ),
    say(op.shade, (v) => (v === "none" ? "no shading" : `shaded ${v}`)),
    ...ownWords(op),
    ...offWords(op, style),
  ].filter((w): w is string => w !== null);
  const head = face.length > 0 ? "style changed" : "style spaced";
  return `${op.toStyle === true ? `${head}, for all its paragraphs` : "spaced"}: ${said.join(", ")}`;
}

/**
 * A styles.md line spaces its style through one of its paragraphs (diff/styles.ts), so its words name the style, not
 * that paragraph; null for any other change.
 */
export function styledWords(
  base: FolderBase,
  c: Extract<FolderChange, { c: "format" }>,
  op: DocOp,
): string | null {
  if (c.at.file !== STYLES_FILE || op.op !== "set_paragraph") return null;
  const b = base.blocks.get(c.anchor)?.block;
  const style = c.style ?? (b !== undefined && "style" in b ? b.style : undefined);
  return style === undefined ? null : `the ${style} ${spacingWords(op)}`;
}

/** A row height set: in mm and in points, since the receipt knows not the page; null takes it off. */
const heightSaid = (h: RowHeight | null): string =>
  h === null
    ? "row height taken off, as high as its words"
    : `row ${heightWord(h, true)} (${Math.round(h.points * 10) / 10} pt)`;

/**
 * What a direct save's table line adds where it wrote under the agent's own pending change of the table from an
 * earlier tracked save (core/ops/table-format.ts): that rejecting that change takes this save's look back too.
 */
export function tablePendingWords(op: SetTable, receipts: readonly Applied[]): string {
  const under = receipts.some(
    (r) =>
      r.mode === "direct" &&
      r.notes.some((n) => n.note === "table_styled" && n.anchor === op.anchor && n.pending === true),
  );
  return under
    ? "; the table's change from an earlier tracked save stays pending, and rejecting it takes this back too"
    : "";
}

/** A table's own look: its style, its rows kept whole, its borders. */
export function tableWords(op: SetTable): string {
  const said = [
    op.tableStyle === undefined ? null : `table style ${op.tableStyle}`,
    op.breakAcrossPages === undefined
      ? null
      : op.breakAcrossPages
        ? "rows may split across pages"
        : "rows not split",
    op.borders === undefined
      ? null
      : op.borders === "none"
        ? "no lines"
        : op.borders === "style"
          ? "lines drawn"
          : `${op.borders} borders`,
    op.headerRow === undefined
      ? null
      : op.headerRow
        ? "first row repeats at the top of each page"
        : "first row no longer repeats",
    op.widths === undefined
      ? null
      : `column widths ${op.widths.map((x) => (x === null ? "kept" : `${x} pt`)).join(", ")}`,
    op.width === undefined
      ? null
      : op.width === null
        ? "as wide as its columns"
        : "points" in op.width
          ? `${op.width.points} pt wide`
          : `${op.width.percent}% of the text width`,
    op.fixedColumns === undefined
      ? null
      : op.fixedColumns
        ? "columns fixed at their widths"
        : "columns fit their words",
    op.gutter === undefined
      ? null
      : op.gutter === null
        ? "gutter taken off, its style's cell margins at the sides"
        : `gutter ${op.gutter} pt between its columns' words`,
    op.cells === undefined ? null : `fills or merges of ${op.cells.length} cells`,
    op.rowHeight === undefined ? null : heightSaid(op.rowHeight),
  ].filter((w): w is string => w !== null);
  return `table set: ${said.join(", ")}`;
}

/**
 * A table's look (diff/looks.ts) as one line, not a line per cell: its own look, its rows kept on one page and its
 * cells spaced, as the save's `receipts` wrote it; null for any other change.
 */
export function tableLookWords(
  base: FolderBase,
  c: Extract<FolderChange, { c: "format" }>,
  receipts: readonly Applied[],
): string | null {
  const ops = c.ops.flatMap((op) => (op.op === "set_paragraph" ? [op] : []));
  const own = c.ops.flatMap((op) => (op.op === "set_table" ? [op] : []));
  if (base.blocks.get(c.anchor)?.block.kind !== "table" || ops.length + own.length !== c.ops.length)
    return null;
  const sample = ops.find((op) => op.keepWithNext !== true) ?? ops[0];
  const { keepWithNext: _kept, ...cells } = sample ?? { op: "set_paragraph", anchor: c.anchor };
  // Keeps on one row's cells alone are the row before the last kept with the last (diff/table-keep.ts, looks.ts).
  const rows = [...base.blocks.values()].flatMap(({ block: b }) =>
    b.kind === "row" && b.table === c.anchor ? [b.cells.flat()] : [],
  );
  const keeps = ops.flatMap((op) => (op.keepWithNext === true ? [op.anchor] : []));
  const headed = own.some((op) => op.headerRow === true) ? (rows[0] ?? []) : [];
  // A header row's own keep is told with the row, but where the rows under it keep too.
  const under = keeps.filter((a) => !headed.includes(a));
  const one = rows.some((r) => under.every((a) => r.includes(a)));
  const kept = under.length === 0 ? [] : keeps;
  const headKept = kept.length === 0 && keeps.length > 0;
  // A keep word the line took off: its rows' keeps off (looks.ts tableOps), a heading's own keep too.
  const off = new Set(
    ops.flatMap((op) =>
      op.keepWithNext !== false && op.keepWithNext !== null
        ? []
        : [...base.blocks.values()].flatMap(({ block: b }) =>
            b.kind === "row" && b.cells.flat().includes(op.anchor) ? [b.anchor] : [],
          ),
    ),
  );
  const said = [
    ...own.map((op) => `${tableWords(op)}${tablePendingWords(op, receipts)}`),
    headKept ? "its header row kept with the row under it" : null,
    kept.length === 0
      ? null
      : one
        ? "its last two rows kept together"
        : "kept on one page: each row but the last kept with the next",
    off.size === 0 ? null : `${plural(off.size, "row")} no longer kept with the next`,
    Object.keys(cells).length > 2 ? `cells ${spacingWords(cells)}` : null,
  ].filter((w): w is string => w !== null);
  return said.length === 0 ? null : said.join("; ");
}
