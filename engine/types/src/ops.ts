// Their schemas are in contracts/src/ops.ts.
import type { AnchorId, CommentKey, OpId, RevisionKey } from "./ids.ts";
import type { PageLayout, SectionStart, SetSection } from "./section.ts";
import type { SetChart } from "./word-charts.ts";
import type { NewCaption, NewContents } from "./word-lists.ts";
import type { NewPicture, SetPicture } from "./word-pictures.ts";
import type { MakeStyle } from "./word-styles.ts";

export type DocOp =
  | ReplaceText
  | InsertBlocks
  | DeleteBlocks
  | RevertOps
  | ReviewRevisions
  | AddComment
  | ReplyComment
  | ResolveComment
  | DeleteComment
  | RewordComment
  | SetStyle
  | MakeStyle
  | SetList
  | FormatRuns
  | SetParagraph
  | SetTable
  | FillSlot
  | FillPlace
  | SetField
  | RepeatItem
  | InsertNote
  | SetLink
  | SetControl
  | AddBookmark
  | SetCustomXml
  | SetCheck
  | SetAlt
  | SetPicture
  | SetChart
  | SetEquation
  | SetRef
  | SetBox
  | SetProperties
  | SetSection
  | UpdateToc;
/** The format writes (doc.format), each recorded as a formatting revision in tracked mode. */
export type FormatOp = SetStyle | SetList | FormatRuns | SetParagraph;
/** The comment writes. Comments are not revisions: no tracked change records them. */
export type CommentOp = AddComment | ReplyComment | ResolveComment | DeleteComment | RewordComment;
export const COMMENT_OPS: ReadonlySet<DocOp["op"]> = new Set<CommentOp["op"]>([
  "add_comment",
  "reply_comment",
  "resolve_comment",
  "delete_comment",
  "reword_comment",
]);

/** Words in one block, named as replace_text names them: the block, then the text it holds there. */
export interface SpanRef {
  readonly anchor: AnchorId;
  /** Match-text notation. Matched after folding look-alikes. */
  readonly expect: string;
  /** 1-based. Required when expect matches more than once in the block. */
  readonly occurrence?: number;
  /** true: no folding. */
  readonly exact?: boolean;
}
export interface ReplaceText extends SpanRef {
  readonly op: "replace_text";
  /** Match-text notation. "" deletes the span. */
  readonly replace: string;
  /** The spans of `replace` the agent marked. Text outside them takes what it replaces. */
  readonly marks?: readonly TypedSpan[];
  /**
   * ⟦field …⟧ tokens `replace` adds, each a copy of the field of the block's part that shows it, and ⟦equation …⟧
   * tokens, each a new equation of its linear form.
   */
  readonly fields?: readonly string[];
  /** What `replace` has in ⟦ ⟧ as words, which look like an object's token and name none. */
  readonly words?: readonly string[];
}
/** Offsets from..to of a new text written with exactly these marks, as its line shows them. */
export interface MarkSpan {
  readonly from: number;
  readonly to: number;
  readonly marks: readonly ("b" | "i" | "u" | "s" | "sup" | "sub")[];
}
/**
 * A span of words put in where two looks meet, such as the end of an underlined span: `side` names the words whose
 * run they copy, those before them or those after them, which says too that they are the new ones among like words.
 */
export interface TypedSpan extends MarkSpan {
  readonly side?: "before" | "after";
}
export interface InsertBlocks {
  readonly op: "insert_blocks";
  readonly where: "before" | "after";
  readonly anchor: AnchorId;
  readonly blocks: readonly NewBlock[];
}
/**
 * Exactly one of text, cells and rows: a paragraph; a row at a row anchor, one text per cell; a column at a cell
 * anchor, one text per row from the top; a new table at a paragraph anchor, its texts row by row.
 */
export interface NewBlock {
  /** May hold ⇥ and ↵, never a ⟦…⟧ token but those `fields` names, or an anchor. Cells' and rows' texts likewise. */
  readonly text?: string;
  /**
   * ⟦field …⟧ tokens of `text`, `cells` or `rows`, each a copy of the field of the part that shows it, and
   * ⟦equation …⟧ tokens, each a new equation of its linear form: alone in its paragraph a display one.
   */
  readonly fields?: readonly string[];
  readonly cells?: readonly string[];
  readonly rows?: readonly (readonly string[])[];
  /**
   * Take style and list membership from this block, or a row its shape, or a table its style and widths. A paragraph
   * that is no list item takes its style's usual look, not this block's own (core/ops/usual.ts).
   */
  readonly like?: AnchorId;
  /**
   * A new table takes the place of the table `like` names, which the batch deletes: its rows say their own heights, and
   * it keeps that table's header flag and its title and description.
   */
  readonly replaces?: true;
  /** Links on words of this block's text. */
  readonly links?: readonly NewLink[];
  /** The spans of `text` the agent marked. */
  readonly marks?: readonly MarkSpan[];
  /** Each new cell's marked spans, in the order of `cells`, or of `rows` row by row. */
  readonly cellMarks?: readonly (readonly MarkSpan[])[];
  /** A new row's or column's cells' fills, six hex digits or "none", in the order of `cells`; null takes the copied cell's. */
  readonly fills?: readonly (string | null)[];
  /**
   * A new row's cells whose words take the look of the cell in their place of another row of the table, by its anchor,
   * or none ("plain": not bold, in no colour of their own); null: the look of the row it copies. A new column's: the
   * cell of that row in the place of the column it goes beside; null: what its own row's cells agree on.
   */
  readonly cellsLike?: readonly (AnchorId | "plain" | null)[];
  /**
   * A new row's, column's or table's cells merged across columns, in the order of `cells`, or of `rows` row by row:
   * true for one the cell before it in its row covers, whose text is "" and which is no cell of its own.
   */
  readonly covered?: readonly boolean[];
  /**
   * A new column's rows, in the order of `cells`, that take no cell of it: one that leaves out the first or the last
   * columns of its table leaves out this one too, and one that ends before it stays as it is.
   */
  readonly leaves?: readonly boolean[];
  /**
   * A new row's, column's or table's cells merged down their columns, in the order of `covered`: "continue" for one that
   * joins the cell above it, whose text is "", and "restart" for one the cell below joins; null for one the rows on
   * either side say it of, or no merge.
   */
  readonly merges?: readonly ("restart" | "continue" | null)[];
  /**
   * A new row whose `like` is a header row, the only row to copy, is a body row of it: it takes the header's borders,
   * widths and paragraphs, not its shading, bold, text colour or repeating.
   */
  readonly body?: true;
  /** A new table's columns' shares of the text width, one per column, such as [3, 1, 1]. */
  readonly widths?: readonly number[];
  /** A table style the document defines, by id or name, for a new table. */
  readonly tableStyle?: string;
  /**
   * A new table's rows kept on one page where the table fits one, every row but the last kept with the next, and its
   * cells' space after in points; a new row's cells kept with the row after it.
   */
  readonly kept?: true;
  /** A new table's last row kept with the next, kept or not, so the paragraph after it starts no page alone. */
  readonly withNext?: true;
  /** A new table's cells' space before, in points. */
  readonly cellSpaceBefore?: number;
  readonly cellSpaceAfter?: number;
  /**
   * A new table that lays out the document's own lines: no lines (the default table style unless `tableStyle` names
   * one), no header row, no shade, no first-row look, cells spaced as their paragraphs are, and no row kept with the
   * next but as its paragraphs carry.
   */
  readonly layout?: true;
  /** A `layout` table each row of which has a cell of more than one paragraph: blocks, parted by room in its cells. */
  readonly parted?: true;
  /**
   * A new table's look as a table's line writes it, over the look it would take: its columns' widths in points, held
   * as they are; its columns fixed; no lines, whatever its style draws; its first row a header row or, false, a row like
   * the others, neither repeated, shaded nor styled as one. `words`: the line's words, which the receipt names.
   */
  readonly lined?: TableLined;
  /**
   * The page a later set_section of the same save gives the section a new table goes into: the table fits its text, and
   * not that of the page the draft still has.
   */
  readonly page?: PageLayout;
  /**
   * Each new row's height, in the order of `rows` (a new table) or for the one row of `cells`; null: a new table's row
   * as high as its words, a new row as high as the row it copies.
   */
  readonly heights?: readonly (RowHeight | null)[];
  /**
   * An empty paragraph, as Word keeps between two tables, before a new table, after it or both, where the save puts
   * another table beside it that the draft does not show there yet.
   */
  readonly apart?: "before" | "after" | "both";
  /**
   * A paragraph copies `like` whole, its own paragraph properties and its mark's run properties, as a list item
   * does.
   */
  readonly copy?: true;
  /**
   * With `copy`: the paragraph `like` names, moved here, `text` its words as they are. Its own runs hold them, so each
   * word keeps its look, one no line shows too. Alone with `like`: the table `like` names goes here whole. Direct, it is
   * the file's own table; tracked, a copy of it, and the batch deletes the table where it stood. Direct, `like` may be a
   * paragraph of the body too, which goes with its notes and pictures.
   */
  readonly moved?: true;
  /**
   * A section break: an empty paragraph whose section properties end the section it goes into, which so splits in
   * two. Both halves start from that section's page setup; the half above takes `setup`, and the half below starts as
   * `start` says. The half below follows the half above's headers and footers. No text, cells or rows.
   */
  readonly section?: { readonly start: SectionStart; readonly setup?: PageLayout };
  /** A picture alone in its paragraph, in the place of text, cells and rows. */
  readonly picture?: NewPicture;
  /** A list of the document's headings or captions, `text` a line over it; alone in its batch, whose draft it lists. */
  readonly contents?: NewContents;
  /** A caption, `text` its words after the label and number. */
  readonly caption?: NewCaption;
}
/**
 * A table row's height in points (w:trHeight, ECMA-376 17.4.81): exactly so high, its words cut off where they run
 * over (w:hRule "exact"), or at least so high, growing with its words ("atLeast").
 */
export interface RowHeight {
  readonly points: number;
  readonly rule: "exact" | "atLeast";
}
/** A new table's look as its line writes it (NewBlock.lined). */
export interface TableLined {
  readonly widths?: readonly number[];
  /** Its whole width, as set_table's; with no `widths`, its columns share it. */
  readonly width?: { readonly points: number } | { readonly percent: number };
  /** The face of its cells' words and marks; a header row that has a colour of its own keeps it. */
  readonly face?: Pick<FormatRuns, "font" | "fonts" | "size" | "color" | "highlight" | "language">;
  readonly fixed?: true;
  /** true: a line on every side where its look draws none. */
  readonly lines?: boolean;
  /** Points between its columns' words: each cell's left and right margin half of it (w:tblCellMar). */
  readonly gutter?: number;
  readonly header?: boolean;
  readonly words: readonly string[];
  /** What its line asked in words no save reads, each quoted with why, left out of its look. */
  readonly left?: readonly string[];
}
/** A link on words of a new block: `expect` in its text, as a span names them. */
export interface NewLink {
  readonly expect: string;
  readonly occurrence?: number;
  readonly target: LinkTarget;
}
/** An external address, or a bookmark of the document by its w:name. */
export type LinkTarget = { readonly url: string } | { readonly bookmark: string };
export interface DeleteBlocks {
  readonly op: "delete_blocks";
  /** expect: the block's first words. */
  readonly targets: readonly { readonly anchor: AnchorId; readonly expect: string }[];
}
/** Alone in its batch. */
export interface RevertOps {
  readonly op: "revert_ops";
  readonly ops: readonly OpId[];
}
/** Which pending changes a review decides. A turn is an author and the w:date its revisions carry. */
export type ReviewSelector =
  | { readonly by: "keys"; readonly keys: readonly RevisionKey[] }
  | { readonly by: "author"; readonly author: string }
  | { readonly by: "turn"; readonly author: string; readonly date: string }
  | { readonly by: "all" };
/** Accept or reject other authors' pending changes, all or none. Alone in its batch. */
export interface ReviewRevisions {
  readonly op: "review_revisions";
  readonly choice: "accept" | "reject";
  readonly select: ReviewSelector;
}
/** A new comment on the span `expect` names in block `anchor`, matched as replace_text matches. */
export interface AddComment extends SpanRef {
  readonly op: "add_comment";
  /** Match-text notation, as a new block's text. */
  readonly text: string;
}
/**
 * `comment`: words of one comment of the thread, matched after folding. `anchor`: the block the thread is listed under.
 * `key`: a comment of the thread by its key, which names it whatever its words.
 */
export interface ReplyComment {
  readonly op: "reply_comment";
  readonly anchor: AnchorId;
  readonly comment: string;
  readonly occurrence?: number;
  readonly key?: CommentKey;
  readonly text: string;
}
export interface ResolveComment {
  readonly op: "resolve_comment";
  readonly anchor: AnchorId;
  readonly comment: string;
  readonly occurrence?: number;
  readonly key?: CommentKey;
  /** The thread, which is resolved, is open again. */
  readonly reopen?: true;
}
/**
 * Deletes the thread `comment` names as a resolve does, its replies with it. With the `key` of a reply, that reply
 * alone goes, and what was replied to it.
 */
export interface DeleteComment {
  readonly op: "delete_comment";
  readonly anchor: AnchorId;
  readonly comment: string;
  readonly occurrence?: number;
  readonly key?: CommentKey;
}
/** Other words for the comment or reply `key` names, which keeps its author, its date, its place and its thread. */
export interface RewordComment {
  readonly op: "reword_comment";
  readonly anchor: AnchorId;
  readonly key: CommentKey;
  readonly text: string;
}
/** A paragraph style the document defines, named by its id or by the name the projection shows. */
export interface SetStyle {
  readonly op: "set_style";
  readonly anchor: AnchorId;
  readonly style: string;
  /** Also remove the paragraph's direct properties other than w:pStyle, w:numPr, the mark's w:rPr and w:sectPr. */
  readonly clear?: boolean;
}
/**
 * List membership: the paragraph joins the list of `like` (default its own list) at `level` (default `like`'s
 * level), starts a new list of `kind` at `level` (default 0) as Word's Bullets and Numbering buttons do, or leaves
 * its list when `remove`.
 */
export interface SetList {
  readonly op: "set_list";
  readonly anchor: AnchorId;
  readonly like?: AnchorId;
  /** 0 to 8, a level the list's definition has. */
  readonly level?: number;
  readonly remove?: boolean;
  /**
   * With `remove`: the paragraph keeps the indent the list gave it, as its own, so a line numbered by hand, "47A.",
   * lines up with the items it stands between.
   */
  readonly keepIndent?: boolean;
  readonly kind?: "bullet" | "number";
  /**
   * A new numbered list's first number as typed, "a)", "(i)", "A.", "1)": the list numbers in that form from that
   * number, as Word's automatic numbered lists take a number typed at a paragraph's start. Only with kind "number".
   */
  readonly numbers?: string;
  /**
   * A new multi-level numbered list's first number at each level as typed, from the first: "C1", "C1.1"; "1.", "1.1".
   * Each level numbers in its form, its parts joined by dots, a deeper level in the last one's form, and the first
   * level from its number. Only with kind "number", and not with `numbers`.
   */
  readonly outline?: readonly string[];
  /**
   * With `like` and `level`: the clause number typed for the joined level, "C1.1". A level the list's definition lacks,
   * or that no paragraph shows, numbers in its form: the level above's text and ".%n", decimal from 1.
   */
  readonly form?: string;
  /**
   * With `like` or `kind`: the paragraph is a new line whose style and look are only those of the line it copied, so it
   * takes the list's in their place.
   */
  readonly fresh?: boolean;
}
/** Run formatting on the span `expect` of the block (the whole block when absent), matched as replace_text matches. */
/** The highlights Word names (ECMA-376 17.18.40, ST_HighlightColor). */
export const HIGHLIGHTS = [
  "yellow",
  "green",
  "cyan",
  "magenta",
  "blue",
  "red",
  "darkBlue",
  "darkCyan",
  "darkGreen",
  "darkMagenta",
  "darkRed",
  "darkYellow",
  "darkGray",
  "lightGray",
  "black",
  "white",
] as const;
export interface FormatRuns {
  readonly op: "format_runs";
  readonly anchor: AnchorId;
  readonly expect?: string;
  readonly occurrence?: number;
  readonly exact?: boolean;
  readonly bold?: boolean;
  readonly italic?: boolean;
  readonly underline?: boolean;
  readonly strike?: boolean;
  readonly script?: "superscript" | "subscript" | "baseline";
  /** A character style the document defines, by id or name; null removes the run's character style. */
  readonly characterStyle?: string | null;
  /**
   * The look of a link, beside set_link, which changes no look: true gives the words the document's Hyperlink style,
   * Word's own added where it has none; false takes that style off them and an underline of their own.
   */
  readonly link?: boolean;
  /** Remove the span's direct run properties other than w:rStyle and the revision marks, before the others apply. */
  readonly clear?: boolean;
  /**
   * The span's own face: a colour as six hex digits or "auto", a highlight as Word names it, a typeface, a size in
   * points. null takes the run's own value off, so its styles' shows.
   */
  readonly color?: string | null;
  readonly highlight?: string | null;
  readonly font?: string | null;
  /**
   * The typeface of its letters of one script alone, as Word keeps one for each (w:rFonts): Latin letters with figures
   * and signs, East Asian letters, complex scripts as Arabic. `font` sets that of every letter the span holds.
   */
  readonly fonts?: {
    readonly latin?: string | null;
    readonly eastAsia?: string | null;
    readonly complex?: string | null;
  };
  readonly size?: number | null;
  /**
   * The language the span's Latin text is checked in, a language tag such as "es-ES" (w:lang's w:val); null takes the
   * run's own off, so its styles' shows.
   */
  readonly language?: string | null;
  /**
   * The face of the paragraph's own mark, which gives a paragraph with no words its height and draws the number before
   * the words of a list's; it names no words.
   */
  readonly mark?: boolean;
}
/**
 * A paragraph's spacing, line spacing, keep with next and alignment, in points and lines; with `toStyle`, those
 * of the block's paragraph style, which every paragraph of the style follows unless it sets its own.
 */
export interface SetParagraph {
  readonly op: "set_paragraph";
  readonly anchor: AnchorId;
  /** Here and in every look below that takes null: null takes the paragraph's own off, so its style's shows. */
  readonly spaceBefore?: number | null;
  readonly spaceAfter?: number | null;
  /** In lines: 1 single, 1.15, 1.5, 2 double. */
  readonly lineSpacing?: number | null;
  readonly keepWithNext?: boolean | null;
  /** Its lines stay on one page (w:keepLines), Word's Keep lines together. */
  readonly keepLines?: boolean | null;
  readonly align?: "left" | "center" | "right" | "justify" | null;
  /** The paragraph starts a new page (w:pageBreakBefore). */
  readonly pageBreakBefore?: boolean | null;
  readonly toStyle?: boolean;
  /**
   * With toStyle: the paragraph style changed, by name, in place of the block's own, for one no block has yet; one of
   * Word's own is defined where the file has none.
   */
  readonly ofStyle?: string;
  /** With toStyle: the style's font face, as Word names it, and its size in points (one font). */
  readonly font?: string;
  /** With toStyle: the style's typeface for the letters of one script alone, over `font` (FormatRuns.fonts). */
  readonly fonts?: { readonly latin?: string; readonly eastAsia?: string; readonly complex?: string };
  readonly size?: number;
  /** With toStyle: the style's text colour, six hex digits or "auto", and whether its text is bold or italic. */
  readonly color?: string;
  readonly bold?: boolean;
  readonly italic?: boolean;
  /**
   * With toStyle: the style's own languages, a language tag such as "en-US" or up to three comma-separated, each in
   * the w:lang slot of its kind (Latin, East Asian, complex script). A language the style carries besides the
   * document's and this names no more is taken off, so its text follows the language above it; null takes them all off.
   */
  readonly language?: string | null;
  /**
   * Its border: a box, a line on its top or bottom, a bar at its left, or none. Consecutive paragraphs with the same
   * border and fill draw as one box, which makes a callout.
   */
  readonly border?: ParagraphBorder | null;
  /** The border's colour, six hex digits; default the text colour. */
  readonly borderColor?: string;
  /** Its fill, six hex digits, or "none". */
  readonly shade?: string | null;
  /** Its own indent, in place of the one it has; null takes its own off. With toStyle those named, and the others stay. */
  readonly indent?: ParaIndent | null;
  /** Its own tab stops, in place of those it has; null or none takes them off. Not with toStyle. */
  readonly tabs?: readonly TabStop[] | null;
  /**
   * The engine's own keep, set by its rule and not asked by the agent: a table's row before the last kept with the
   * last. Written direct in a tracked draft too, and named by no check or count of the agent's changes.
   */
  readonly rule?: true;
}
export type ParagraphBorder = "box" | "top" | "bottom" | "left" | "none";
/** A paragraph's own indent in points from the margins; `first` the first line's, negative for a hanging indent. */
export interface ParaIndent {
  readonly left?: number;
  readonly right?: number;
  readonly first?: number;
}
/** A tab stop: its place in points from the left margin, how text lines up at it (left when absent), its leader. */
export interface TabStop {
  readonly pos: number;
  readonly align?: "center" | "right" | "decimal" | "bar";
  readonly leader?: "dot" | "hyphen" | "underscore" | "heavy" | "middleDot";
}
/**
 * A table's look: a table style the document defines, by id or name, and its own borders: none, light single lines,
 * or single black lines. A style alone takes off the table's own borders, which would hide the style's.
 */
export interface SetTable {
  readonly op: "set_table";
  /** A table's anchor, or a row's for breakAcrossPages and rowHeight alone. */
  readonly anchor: AnchorId;
  /** false: each row it names stays whole on one page, Word's "allow row to break across pages" off. */
  readonly breakAcrossPages?: boolean;
  readonly tableStyle?: string;
  /** "style": its own borders off, so its style's show, or light ones where that draws none or it names none. */
  readonly borders?: "none" | "light" | "single" | "style";
  /**
   * Each grid column's width in points, left to right; null keeps that column's. A table's anchor. At most 63
   * columns, Word's grid limit, each at most 1584 pt, a 22-inch page.
   */
  readonly widths?: readonly (number | null)[];
  /** true: the first row repeats at the top of each page the table runs onto, Word's "repeat as header row". */
  readonly headerRow?: boolean;
  /** The table's whole width: points, a percent of the text width, or null for as wide as its columns (w:tblW). */
  readonly width?: { readonly points: number } | { readonly percent: number } | null;
  /** true: its columns keep their widths whatever their words, Word's fixed layout; false: they fit their words. */
  readonly fixedColumns?: boolean;
  /**
   * Points between its columns' words: the table's own left and right cell margins each half of it (w:tblCellMar);
   * null takes its own side margins off, so its style's apply.
   */
  readonly gutter?: number | null;
  /** Cells' own fills and vertical merges, each cell by its own anchor; a table's anchor, and no other field. */
  readonly cells?: readonly CellSet[];
  /** Each row's height it names, a table's every row or a row alone; null: as high as its words (no w:trHeight). */
  readonly rowHeight?: RowHeight | null;
}
/** One cell's fill and its place in a vertical merge, each left as it is when absent. */
export interface CellSet {
  readonly anchor: AnchorId;
  /** Six hex digits, or "none". */
  readonly fill?: string;
  /** Word's w:vMerge: "restart" starts a merge down the column, "continue" joins the cell above's, "none" ends it. */
  readonly merge?: "restart" | "continue" | "none";
  /**
   * How many of the table's columns the cell covers, alone in its CellSet: more, and the cells after it of its row up
   * to there go with their words; fewer, and a new cell of its look stands in each column it leaves, as `then` gives them.
   */
  readonly span?: number;
  readonly then?: readonly PartedCell[];
}
/** A cell parted from a merged one: its words with exactly these marks, and its fill where it is not the merged one's. */
export interface PartedCell {
  readonly text: string;
  readonly marks?: readonly MarkSpan[];
  readonly fill?: string;
}
/**
 * Fill the content controls whose w:tag is `name`, or the MERGEFIELDs of that name. Every match fills unless
 * `occurrence` picks one. An inline control or a merge field takes `text`, a block control `blocks`.
 */
export interface FillSlot {
  readonly op: "fill_slot";
  readonly by: "control" | "merge_field";
  readonly name: string;
  readonly occurrence?: number;
  readonly text?: string;
  readonly blocks?: readonly NewBlock[];
}
/**
 * Fill the form field at `place` (1-based, in reading order) of the block's: a content control that is no check box,
 * by its words, or an older form field for text or with a list. A drop-down takes an item as it reads.
 */
export interface FillPlace {
  readonly op: "fill_place";
  readonly anchor: AnchorId;
  readonly place: number;
  readonly text: string;
}
/**
 * Gives a field of a form its value, wherever it stands: in a paragraph, a cell, a text box in each of its forms, or
 * round several paragraphs. `anchor`: the block whose line shows it, `field`: its own name in the file (FormField.raw),
 * `nth`: which of the block's fields of that name, from 1. Words are as the field shows them, a line for each paragraph
 * and line ("" empties it, and it shows its hint again), and `day` the day they name, "2027-03-02", in a date's field; a
 * box is ticked or cleared, which is no revision, as Word tracks no tick, and neither is an older list's choice.
 */
export interface SetField {
  readonly op: "set_field";
  readonly anchor: AnchorId;
  readonly field: string;
  readonly nth?: number;
  readonly value: string | boolean;
  readonly day?: string;
}
/**
 * An item of a form's repeating section (w15:repeatingSection), as the rows of one boat in a list of boats. `anchor`: a
 * block whose line shows it, one of its rows or the block that holds the whole section; `item`: its w:id, and `nth`: which
 * of the block's items of that id, from 1. With `as`, a w:id no control has, a copy of it stands right after it: its words
 * and fields as they are, less what ties a field to data, comments, bookmarks and all but the first item of a section in
 * it. Without, it goes, and the section keeps one item at least.
 */
export interface RepeatItem {
  readonly op: "repeat_item";
  readonly anchor: AnchorId;
  readonly item: string;
  readonly nth?: number;
  readonly as?: number;
}
/** A note reference after the words, and a new note that holds the blocks. */
export interface InsertNote extends SpanRef {
  readonly op: "insert_note";
  readonly kind: "fn" | "en";
  readonly blocks: readonly NewBlock[];
}
/** Links the words, gives the link whose text they are a new target, or with null unlinks them. Not a revision. */
export interface SetLink extends SpanRef {
  readonly op: "set_link";
  readonly target: LinkTarget | null;
  /**
   * The words may be part of a link, or hold links or parts of them, and may stand in a pending insertion: each link
   * they take words of keeps its address on the words left to it.
   */
  readonly split?: true;
}
/** Wraps the words in a rich-text inline content control, or with null unwraps the control whose text they are. */
export interface SetControl extends SpanRef {
  readonly op: "set_control";
  readonly control: { readonly tag: string; readonly title?: string } | null;
}
/**
 * Puts a bookmark around the words: a start before them and an end after them, with an id no other bookmark of the
 * file has. Not a revision, as Word tracks none. `name` is Word's kind of name (BOOKMARK_NAME), unique in the file.
 */
export interface AddBookmark extends SpanRef {
  readonly op: "add_bookmark";
  readonly name: string;
}
/**
 * Ticks or clears check box `box` (1-based, in reading order) of the block: a content control's (its state and the
 * glyph it shows) or a form field's. Not a revision, as Word does not track a tick.
 */
export interface SetCheck {
  readonly op: "set_check";
  readonly anchor: AnchorId;
  readonly box: number;
  readonly checked: boolean;
}
/**
 * Writes the alt text of picture `picture` (1-based, in reading order, of those whose line shows alt text) of the
 * block, or of the floating picture `anchor` names; "" takes it off. Not a revision, as Word tracks none.
 */
export interface SetAlt {
  readonly op: "set_alt";
  readonly anchor: AnchorId;
  readonly picture: number;
  readonly text: string;
}
/**
 * Writes equation `equation` (1-based, in reading order) of the block as `text`, its linear form with figures, symbols
 * or words changed (contracts marks/equation.ts): each run of the equation takes its new text in place, its structure
 * and look kept. Tracked, each changed run's old words go in a deletion and its new ones in an insertion inside the
 * equation, as Word marks them.
 */
export interface SetEquation {
  readonly op: "set_equation";
  readonly anchor: AnchorId;
  readonly equation: number;
  readonly text: string;
}
/**
 * Leads cross-reference `ref` (1-based, in reading order, of the block's REF fields its line shows) to the one clause
 * or heading of the body that `shown` names as the document stands now: by its number, in full or in the form the
 * reference shows, or by a heading's words. The reference then shows it, its code written anew where it led elsewhere,
 * and a clause that has no bookmark takes one. One that shows it already stays as it is. With `occurrence` in the place
 * of `ref`, the words `shown` themselves, at their occurrence (1-based) outside the block's ⟦…⟧ tokens, become such a
 * reference. `was` says that the words are plain ones that only seem to be meant so, and which paragraphs had that number
 * before: they stay words, but where one of those has it now, or, where none had it, one place alone. With `page`, `ref`
 * counts the block's PAGEREF fields in place of those: the field keeps its code, and shows the page number `shown`.
 * With `caption`, words `shown`, "Figure 2", name the `nth` of the body's captions with that label, `of` in all, by
 * whatever number it has then, which the reference shows.
 */
export interface SetRef {
  readonly op: "set_ref";
  readonly anchor: AnchorId;
  readonly ref?: number;
  readonly occurrence?: number;
  readonly shown: string;
  readonly was?: readonly AnchorId[];
  readonly page?: true;
  readonly caption?: { readonly nth: number; readonly of: number };
}
/**
 * Writes words of the text box `anchor` names, a paragraph each: `paragraph` counts, from 1, those of the box that show
 * words, as its line quotes them, `was` is what it reads and `text` what it reads then, each link as [words](address).
 * The words that change are changed as replace_text changes a paragraph's, tracked in tracked mode, and in every form
 * the file holds the box in, DrawingML and VML. A link keeps its place and takes other words and another address, which
 * is not tracked; none is made or taken off.
 */
export interface SetBox {
  readonly op: "set_box";
  readonly anchor: AnchorId;
  readonly words: readonly BoxWords[];
}
export interface BoxWords {
  readonly paragraph: number;
  readonly was: string;
  readonly text: string;
}
/**
 * The file's own properties Word shows in File > Info: the title, subject, author, last editor, keywords (its Tags),
 * description (its Comments) and category in docProps/core.xml, the manager and company in docProps/app.xml. A field left out stays as it is; "" empties it. Not a revision, as Word
 * tracks none.
 * `language`, a language tag such as "en-US", or up to three comma-separated: the document's proofing languages, as
 * Word's Set Proofing Language for the whole document sets them. Word keeps one for Latin text (w:val), one for East
 * Asian text (w:eastAsia) and one for complex scripts (w:bidi); each tag goes where its kind says, and a kind not named
 * keeps its own. The default (styles.xml's w:docDefaults) and each style that carried an old one take it untracked;
 * each run that carried an old one takes it as a format change, tracked in tracked mode. A run marked in another
 * language keeps it.
 * `unmark`: languages taken off the styles or the runs marked with them besides the document's, which then follow
 * the language above them: each tag in a slot whose script the document's text holds, where it is not the default's.
 * Styles untracked, as Word tracks no change of a style; runs as a format change.
 * `editing`: Word's Restrict Editing, what a person may still do in the file: turned on with no password, or off. One
 * with a password is refused.
 */
export interface SetProperties {
  readonly op: "set_properties";
  readonly title?: string;
  readonly subject?: string;
  readonly author?: string;
  readonly lastModifiedBy?: string;
  readonly manager?: string;
  readonly company?: string;
  readonly keywords?: string;
  readonly description?: string;
  readonly category?: string;
  readonly language?: string;
  readonly unmark?: readonly LanguageMark[];
  readonly editing?: EditingLeft;
}
/** What Word's Restrict Editing leaves a person: "none" restricts nothing. */
export type EditingLeft = "none" | "forms" | "comments" | "trackedChanges" | "readOnly";
/** A language taken off the styles or the runs marked with it (SetProperties.unmark). */
export interface LanguageMark {
  readonly language: string;
  readonly from: "styles" | "runs";
}
/**
 * What a table of contents held before a save changed the file, by which update_toc rebuilds it: the kinds of
 * paragraph it had entries for, each with its level and how its numbers were written, whole, less their full stop or
 * not at all; headings it held whose kind it did not; the kinds its switches name that it had no entry for; each heading
 * it held, by its words, with the page number its entry showed, "" for none; and why it cannot be numbered, in words
 * that end a sentence, null where it can. `instr`, the field's instruction, names it. `starts`: how its entries of a
 * level start where that is not as their headings do: `as`, "1⇥", for the headings whose number is of the form `of`,
 * "0.".
 */
export interface ContentsHeld {
  readonly instr: string;
  readonly takes: readonly {
    readonly kind: string;
    readonly level: number;
    readonly numbers: "whole" | "bare" | "none";
  }[];
  readonly keeps: readonly { readonly text: string; readonly level: number }[];
  readonly leaves: readonly string[];
  readonly pages: readonly { readonly text: string; readonly page: string }[];
  readonly starts?: readonly { readonly level: number; readonly of: string; readonly as: string }[];
  readonly off: string | null;
}
/**
 * Word's Update Table on each table of contents of the body whose entries no longer match the headings it collects:
 * its entries rebuilt from those headings, as its field's switches say, with page numbers. `pages`: the page a layout
 * drew each block on, counted from 1, by the block's anchor; a block it leaves out lies on the page of the block
 * before, and each page is numbered as its section's page numbering says. `numbers`, in place of pages: the numbers of
 * the pages that some headings stand on, by the block's anchor and, in a control, which of its paragraphs it is, from 0. With no pages, an entry keeps the number
 * its heading's old entry showed; one of a new heading, or one that moved, takes the number the entries on both sides
 * of it show, 1 above one on page 1, or none. `held`: what each table held before the save, in reading order; one
 * that cannot be numbered is left as it is. Tracked entry by entry: one that stays holds no change, one whose number,
 * page or words changed has those struck and written, and one that went or is new is a paragraph deleted or inserted.
 * Alone in its batch.
 */
export interface UpdateToc {
  readonly op: "update_toc";
  readonly pages?: readonly { readonly anchor: AnchorId; readonly page: number }[];
  readonly numbers?: readonly { readonly anchor: AnchorId; readonly held?: number; readonly number: string }[];
  readonly held?: readonly ContentsHeld[];
}
/** Writes, or with null removes, one entry of the custom XML data part whose root is in `namespace`. */
export interface SetCustomXml {
  readonly op: "set_custom_xml";
  readonly namespace: string;
  readonly key: string;
  readonly value: string | null;
}

/**
 * A name Word keeps for a bookmark: a letter, then letters, digits and underscores, 40 characters at most. Word drops
 * a longer one when it opens the file (checked in Word on 2026-12-04), and a leading "_" hides it.
 */
export const BOOKMARK_NAME: RegExp = /^\p{L}[\p{L}\p{Nd}_]{0,39}$/u;
/** What a name that fails BOOKMARK_NAME is told, by the op's schema and by the core's writer alike. */
export const BOOKMARK_NAME_RULE =
  "a letter, then letters, digits and underscores, 40 characters at most, as Word keeps";
/** A language tag as Word writes one in w:lang: a language, then a region or script, as "en-US" or "sr-Latn-RS". */
const TAG = "[A-Za-z]{2,3}(?:-[A-Za-z0-9]{2,8})*";
/** One to three language tags, comma-separated: set_properties' language. */
export const LANGUAGE_TAGS: RegExp = new RegExp(`^${TAG}(?:, ?${TAG}){0,2}$`, "u");
const CITE_BOOKMARK = /^bc([0-9a-f]{8})([0-9a-f]{4})([0-9a-f]{4})([0-9a-f]{4})([0-9a-f]{12})$/iu;
/**
 * Carrier 1 of a citation: the bookmark around the cited words, named "bc" and the binding id's 32 hex digits, 34
 * characters.
 */
export function citeBookmarkName(bindingId: string): string {
  return `bc${bindingId.replaceAll("-", "").toLowerCase()}`;
}
/** The binding id a citation's bookmark name holds, with its dashes; null for any other name. */
export function citeBookmarkId(name: string): string | null {
  const m = CITE_BOOKMARK.exec(name);
  return m === null ? null : m.slice(1).join("-").toLowerCase();
}
/** A citation's link: its target's path is this prefix and the binding id. */
export const SOURCE_LINK_PATH = "/sources/";
/** The root namespace of the custom XML data part that holds each binding's anchor copy. */
export const CITATION_PART_NAMESPACE = "urn:ao:citations:1";
