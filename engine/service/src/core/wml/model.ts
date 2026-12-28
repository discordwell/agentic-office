// The document model: what the reader found in each story, as blocks of pieces, with the token index of every
// element so a writer can find it again. It says what the file holds; the projection decides how to show it.
import type { ConstructId, RevisionShape, StoryPlace } from "@agentic-office/contracts";
import type { PartName, RowHeight, StoryScope } from "@agentic-office/types";
import type { Numbering } from "../styles/numbering.ts";
import type { ParaProps } from "../styles/para.ts";
import type { RunProps } from "../styles/props.ts";
import type { CellStyle } from "../styles/resolve.ts";
import type { NumRef, StyleSheet } from "../styles/styles.ts";
import type { ControlProps } from "./controls.ts";
import type { FormField } from "./form-field.ts";
import type { Named } from "./names.ts";

export interface Revision {
  readonly kind: "ins" | "del" | "moveFrom" | "moveTo" | "format";
  /** w:id as written, "" when it is missing. */
  readonly id: string;
  /** The w:id that names its change: its own, or the first half's of a revision split in two (read/halves.ts). */
  readonly change: string;
  readonly author: string | null;
  readonly date: string | null;
  /** Token index of the revision element. */
  readonly at: number;
}

/** A revision shape the reader will not edit around (unsafe_revision_shape), and where it is. */
export interface ShapeProblem {
  readonly shape: Extract<
    RevisionShape,
    "nested_too_deep" | "malformed_markup" | "revision_without_author"
  >;
  readonly at: number;
  readonly detail: string;
}

interface Leaf {
  /** Token index of the w:r that holds it, or of the element itself when it is not in a run. */
  readonly run: number;
  readonly el: number;
  /** The enclosing w:ins, w:del, w:moveFrom and w:moveTo, the outermost first. */
  readonly revs: readonly Revision[];
  /** Effective, through the style chain. */
  readonly props: RunProps;
  readonly direct: RunProps;
  /** The run's character style id, or null. */
  readonly rStyle: string | null;
  /** The run's w:rPrChange, a pending format change. */
  readonly format: Revision | null;
}

/** An object kept whole: a note reference, a picture, a symbol, a page break, a floating unit. */
export interface ObjectPiece extends Leaf {
  readonly k: "object";
  readonly construct: ConstructId;
  /** What the token or the opaque line says: 'picture "Map"', "symbol F0E0 Wingdings", "page break". */
  readonly label: string;
  /** A picture's alt text, "" for none; null for an object that shows none. */
  readonly alt: string | null;
  /** For a note reference, or a note's own mark (own), the note it names. Its number is WDoc.noteNumbers'. */
  readonly note: { readonly kind: "fn" | "en"; readonly id: string; readonly own: boolean } | null;
  /** A text box's blocks, those of each box where a group of shapes holds several. Their words show on its line. */
  readonly inner: readonly WBlock[];
  /** The texts pending changes inside it hold, an equation's (math.ts), each with those changes. */
  readonly within?: readonly InnerText[];
}

/** A text inside an object, shown or deleted, and the pending changes inside the object around it, outermost first. */
export interface InnerText {
  readonly text: string;
  readonly revs: readonly Revision[];
}

/** A HYPERLINK field shown as the link it is (link-field.ts): its code, and the runs that hold its codes. */
export interface LinkField {
  readonly instr: string;
  /** The run of its separate marker, which ends the codes before its words; a w:fldSimple's own token. */
  readonly last: number;
  /** The run of its end marker; a w:fldSimple's own token. */
  readonly end: number;
}

export type Piece =
  | (Leaf & { readonly k: "text"; readonly text: string })
  | (Leaf & { readonly k: "tab" })
  | (Leaf & { readonly k: "break" })
  | ObjectPiece
  | {
      readonly k: "field";
      readonly construct: "field.simple" | "field.complex";
      readonly instr: string;
      readonly result: readonly Piece[];
      /** Token index of the w:fldSimple, or of the run holding the begin w:fldChar. */
      readonly at: number;
      /** Token index of the run holding the end w:fldChar; the w:fldSimple again; -1 when it never ended. */
      readonly end: number;
      readonly revs: readonly Revision[];
      /** A legacy form check box (w:ffData's w:checkBox): whether it is ticked, w:checked else w:default. */
      readonly box?: boolean;
      /** An older form field that takes words: a text field, or a drop-down with its entries. */
      readonly form?: FormField;
    }
  | {
      readonly k: "link";
      readonly at: number;
      /** The relationship's target, with "#" and the place in it the link names; or "#" and the bookmark's name. */
      readonly target: string;
      readonly children: readonly Piece[];
      /** A HYPERLINK field's, `at` its w:fldSimple or the run of its begin marker; absent for a w:hyperlink. */
      readonly field?: LinkField;
    }
  | {
      readonly k: "control";
      readonly at: number;
      /** w:tag, else w:alias, else "". */
      readonly tag: string;
      readonly props: ControlProps;
      readonly children: readonly Piece[];
      /** The enclosing revisions, the outermost first. */
      readonly revs: readonly Revision[];
    }
  | {
      readonly k: "mark";
      readonly mark: "comment_start" | "comment_end" | "comment_ref";
      readonly id: string;
      readonly at: number;
    };

/** Constructs counted by the reader where no piece shows them (bookmarks, custom XML, run splits). */
export type Counted = Partial<Record<ConstructId, number>>;

export interface WPara {
  readonly k: "p";
  readonly at: number;
  readonly styleId: string | null;
  readonly numPr: NumRef | null;
  readonly outlineLvl: number | null;
  /** Token index of the pPr's w:sectPr, or -1. */
  readonly sect: number;
  /** A revision of the paragraph mark (pPr/rPr): inserted, deleted or moved. */
  readonly mark: Revision | null;
  /** A pending w:pPrChange. */
  readonly markFormat: Revision | null;
  /** The paragraph mark's own run properties (pPr/rPr), which its list label takes, such as its language. */
  readonly markProps: RunProps;
  /** Its own spacing, keep with next, alignment and indent (styles/para.ts). */
  readonly para: ParaProps;
  readonly pieces: readonly Piece[];
  /** What the cell that holds it gives it of its table's style; none outside every table. */
  readonly cell?: CellStyle;
  readonly counted: Counted;
  readonly shapes: readonly ShapeProblem[];
  /** The block-level content control round this paragraph alone, which `pieces` shows as the one control it holds. */
  readonly held?: WSdtBlock;
}
export interface WCell {
  readonly at: number;
  readonly span: number;
  readonly vmerge: "restart" | "continue" | null;
  /** A pending w:cellIns (ins), w:cellDel (del) or w:cellMerge (format) of tcPr. */
  readonly mark: Revision | null;
  readonly blocks: readonly WBlock[];
  /** The content control round the cell, where its one paragraph does not read as holding it (held.ts). */
  readonly control?: { readonly at: number; readonly props: ControlProps };
}
export interface WRow {
  readonly at: number;
  readonly header: boolean;
  /** w:cantSplit: Word keeps the row whole on one page. */
  readonly whole: boolean;
  /** w:trHeight, exact or at least (rowHeight in blocks.ts); null for none, or a height of its words. */
  readonly height: RowHeight | null;
  /** A pending insertion or deletion of the row, trPr's w:ins or w:del. */
  readonly mark: Revision | null;
  readonly cells: readonly WCell[];
}
export interface WTable {
  readonly k: "tbl";
  readonly at: number;
  readonly styleId: string | null;
  readonly rows: readonly WRow[];
}
/** A block-level content control: one opaque unit (coverage control.block). */
export interface WSdtBlock {
  readonly k: "sdt";
  readonly at: number;
  readonly tag: string;
  readonly props: ControlProps;
  readonly blocks: readonly WBlock[];
}
export type WBlock = WPara | WTable | WSdtBlock;

export interface Story {
  readonly scope: StoryScope;
  readonly part: PartName;
  readonly named: Named;
  /** Its part's relationships: what each leads to, by its id. */
  readonly rels: ReadonlyMap<string, string>;
  readonly blocks: readonly WBlock[];
  /** Constructs counted outside every block, such as a bookmark between two paragraphs. */
  readonly counted: Counted;
  /** A header's or footer's sections and pages (sections.ts); absent for every other story. */
  readonly shows?: readonly StoryPlace[];
}

export interface CommentInfo {
  readonly id: string;
  readonly author: string;
  readonly date: string;
  /** The comment's paragraphs, as blocks of the cmt story. */
  readonly blocks: readonly WPara[];
  readonly replyTo: string | null;
  readonly resolved: boolean;
  /** w14:paraId of its last paragraph, upper case, "" when it has none: what commentsExtended keys it by. */
  readonly paraId: string;
  /** Its w16cid:durableId in commentsIds, by that paraId, or null. */
  readonly durableId: string | null;
  /**
   * The entry the set-aside part keeps by its durableId, or by its paraId where another tool dropped commentsIds
   * (core/bring/aside.ts): set for a comment ao set aside a change in, and only for one; null for every other comment,
   * whatever its words.
   */
  readonly aside: AsideEntry | null;
}

/** A set-aside change's entry: the reviewer's own date, and the SHA-256 of the words ao wrote (null in older entries). */
export interface AsideEntry {
  /** The durableId it is kept by, upper case. */
  readonly key: string;
  /** The paraId of the comment's last paragraph, upper case; null in an entry written before. */
  readonly para: string | null;
  readonly date: string;
  readonly sha256: string | null;
  /** The reviewer whose change it is, as ao named them in the comment's words; null in an entry written before. */
  readonly reviewer: string | null;
}

export interface WDoc {
  readonly sheet: StyleSheet;
  readonly numbering: Numbering;
  /** body first, then headers, footers, footnotes, endnotes and comments, as each exists. */
  readonly stories: readonly Story[];
  readonly comments: ReadonlyMap<string, CommentInfo>;
  /** By "fn:<w:id>" and "en:<w:id>": the number a reader sees, in the order the body first refers to each note. */
  readonly noteNumbers: ReadonlyMap<string, number>;
  /** Word's Restrict Editing is enforced, so no header or footer may be edited (sections.ts). */
  readonly restricted: boolean;
  /** Word hyphenates its words at the ends of lines (w:autoHyphenation). */
  readonly hyphenated: boolean;
}
