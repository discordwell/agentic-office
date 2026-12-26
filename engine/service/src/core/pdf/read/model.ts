// The PDF model: what core/pdf/read makes of a file at open. Internal to the service; outside the core it is the
// opaque OpenPdf. Value types a contracts file names live in contracts/src/pdf/model-*.ts.
import type {
  Attachment,
  EngineDoc,
  FontFact,
  FormModel,
  KeptObject,
  NoteModel,
  OutlineItem,
  PdfBlockKind,
  PdfEncryption,
  PdfHiddenFact,
  PdfTextKind,
  Rights,
  SignatureModel,
  TagFacts,
} from "@agentic-office/contracts";
import type {
  AnchorId,
  ObjRef,
  PageKey,
  PdfBox,
  Rect,
  SigKey,
  StampAt,
} from "@agentic-office/types";
import type { FormOwn, ObjectDoc, PdfValue, RevisionSpan, XrefForm } from "../objects/index.ts";
import type { PlaceFound } from "./places.ts";
import type { Stored } from "./stored.ts";

export interface PdfModel {
  /** "%PDF-1.7"; the catalog's /Version wins when later. */
  readonly header: string;
  readonly bytes: number;
  /** In file order; the last is current. */
  readonly revisions: readonly Revision[];
  /** linearized: true only when the linearization dictionary's /L equals the file's length. */
  readonly xref: {
    readonly last: XrefForm;
    readonly repaired: boolean;
    readonly linearized: boolean;
  };
  readonly kind: "document" | "portfolio" | "xfa_dynamic";
  /** The handler that opened an encrypted file, and what its /P permits; null when the file is not encrypted. */
  readonly encryption: PdfEncryption | null;
  readonly writable:
    | { readonly ok: true }
    | { readonly ok: false; readonly why: "portfolio" | "xfa_dynamic" | "repaired_signed" };
  /** Page-tree order. */
  readonly pages: readonly PageModel[];
  /** The pages its tree lists again, from 1, one for each time: a viewer counts each, and the core only once. */
  readonly listedAgain: readonly number[];
  readonly fonts: ReadonlyMap<ObjRef, FontFact>;
  readonly form: FormModel | null;
  /** What the form itself sets each box, under what a save of ours stored to fit a value (form-own.ts). */
  readonly formOwn: FormOwn;
  /** Markup annotations; widgets and links are elsewhere. */
  readonly notes: readonly NoteModel[];
  readonly signatures: readonly SignatureModel[];
  readonly rights: Rights;
  readonly outline: readonly OutlineItem[];
  /** Named destinations: page operations keep them. */
  readonly destinations: number;
  readonly attachments: readonly Attachment[];
  /** null: no /StructTreeRoot. */
  readonly tags: TagFacts | null;
  readonly meta: PdfMeta;
  /** Counted, never run. */
  readonly scripts: PdfScripts;
  /** Printed in every header. */
  readonly hidden: readonly PdfHiddenFact[];
  /** Carried as bytes, never written. */
  readonly kept: readonly KeptObject[];
}
export interface PdfMeta {
  readonly title: string | null;
  /** The document's other properties a person can read in a viewer's properties pane. */
  readonly author: string | null;
  readonly subject: string | null;
  readonly keywords: string | null;
  readonly producer: string | null;
  readonly xmp: boolean;
  /** The XMP's pdfaid part and conformance, "2B". */
  readonly pdfa: string | null;
  readonly pdfua: boolean;
}
export interface PdfScripts {
  readonly document: number;
  readonly formats: number;
  readonly calculations: number;
  readonly other: number;
}
/** index: 1-based. objects: the objects its sections list in use. signedBy: the signatures whose range ends in it. */
export interface Revision extends RevisionSpan {
  readonly index: number;
  readonly objects: number;
  readonly signedBy: readonly SigKey[];
}

export type Inherited = "MediaBox" | "CropBox" | "Rotate" | "Resources";
export interface PageBoxes {
  readonly media: PdfBox;
  readonly crop: PdfBox;
  readonly trim: PdfBox | null;
  readonly bleed: PdfBox | null;
  readonly art: PdfBox | null;
}
export interface PageImage {
  readonly rect: Rect;
  readonly px: { readonly w: number; readonly h: number };
  /** Share of the crop box. */
  readonly covers: number;
}
/** A shape or line a page draws, where it is drawn in display space, and its colour, "#rrggbb". */
export interface Drawn {
  readonly x0: number;
  readonly top: number;
  readonly x1: number;
  readonly bottom: number;
  readonly color: string;
  /** The space strokes that draw no box take, or a side of it, as round an arrow's head: no line stands there. */
  readonly open?: true;
}
/** Words a page holds that no person sees on it, by why, the first of them. */
export interface UnseenWords {
  readonly fact: "white_text" | "invisible_text" | "text_outside_crop";
  readonly text: string;
}
/** A line of words a page holds past what it shows; `whole`: no part of it shows. */
export interface PastEdge {
  readonly text: string;
  readonly whole: boolean;
}
/** Words set on a page as a mark, large or across it. */
export interface PageMark {
  readonly text: string;
  readonly across: boolean;
  /** Something drawn later hides all of it. */
  readonly under: boolean;
  /** The page's words that it makes hard to read, drawn over them with nothing to see them through. */
  readonly spoils: readonly string[];
}

export interface PageModel {
  readonly anchor: AnchorId;
  readonly key: PageKey;
  readonly ref: ObjRef;
  /** /PageLabels as a viewer prints it: "iv", "A-3". */
  readonly label: string | null;
  readonly boxes: PageBoxes;
  /** Read from the page tree; a write never copies them down. */
  readonly inherited: readonly Inherited[];
  readonly rotate: 0 | 90 | 180 | 270;
  readonly userUnit: number;
  /** "Letter portrait", "A4 landscape", "8.5 × 14 in", after /Rotate. */
  readonly size: string;
  readonly text: PdfTextKind;
  /** Nothing drawn inside the crop box but white fills. */
  readonly blank: boolean;
  readonly unseen: readonly UnseenWords[];
  readonly pastEdge: readonly PastEdge[];
  readonly marks: readonly PageMark[];
  /** What its drawing takes in the file, for a page with no words; null for one with words. */
  readonly stored: Stored | null;
  readonly lines: readonly TextLine[];
  readonly blocks: readonly TextBlock[];
  readonly images: readonly PageImage[];
  /** The black boxes its content draws, with no visible text on them, each with its anchor. `picture`: a picture under it still holds something there. */
  readonly darkBoxes: readonly { readonly anchor: AnchorId; readonly rect: Rect; readonly picture: boolean }[];
  /** Its printed rules, thin horizontal paths: a form's rows, which a value is drawn clear of. */
  readonly rules: readonly Rect[];
  /** Its shapes filled in a colour, such as shaded bars, which a note's mark is placed clear of. */
  readonly fills: readonly Drawn[];
  /** The lines it draws, a table's grid lines among them, which a note's mark is placed clear of. */
  readonly strokes: readonly Drawn[];
  /** The empty places it prints for answers, on a file with no form fields, each with its anchor. */
  readonly places: readonly PagePlace[];
  /** The stamps its content prints, in content order (core/pdf/stamp). */
  readonly stamps: readonly PageStamp[];
  /** The answers ao wrote into its places as part of its content, in content order (core/pdf/answer). */
  readonly answers: readonly PageAnswer[];
  /** The fields whose widgets sit on the page. */
  readonly widgets: readonly AnchorId[];
  /** The anchor of the page's form area, which fb folds the label lines into; null with no widget. */
  readonly formArea: AnchorId | null;
  /** The lines the label finder used, by index into `lines`, with the fields each labels: fb's fold. */
  readonly labelLines: readonly { readonly line: number; readonly fields: readonly AnchorId[] }[];
  readonly notes: readonly AnchorId[];
  /** sharedWith: pages that draw the same form XObject. */
  readonly content: {
    readonly streams: readonly ObjRef[];
    readonly sharedWith: readonly PageKey[];
  };
}
/**
 * A line of text the page's content prints as a pagination artifact and nothing else: where it sits as the page is
 * shown, its text, its size, its box and baseline in display space, the font its first run is drawn in as the
 * resources it was drawn with hold it, and the content stream that holds its marked section whole with the section's
 * bytes in that stream's data (null when the section runs across streams).
 */
export interface PageStamp {
  readonly at: StampAt;
  readonly text: string;
  /** Its text where wide gaps part it, as a head's title at the left and its date at the right, left to right. */
  readonly parts: readonly { readonly text: string; readonly x0: number; readonly x1: number }[];
  readonly size: number;
  readonly rect: Rect;
  readonly base: number;
  readonly font: { readonly name: string; readonly entry: PdfValue };
  /** Its first character's font dictionary (null when its name matches none of the page's), weight and fill, "#rrggbb". */
  readonly drawn: { readonly font: ObjRef | null; readonly bold: boolean; readonly color: string };
  readonly in: { readonly stream: ObjRef; readonly from: number; readonly to: number } | null;
}
/**
 * An answer ao wrote into a place a page prints for one, as part of its content (core/pdf/answer): the place, by its
 * order among the page's places once they are read (null when none has its box); the place's box it names; its text;
 * the box its glyphs fill and the characters it draws, which the page's lines leave out; and the content stream that
 * holds its marked section whole, with the section's bytes in that stream's data (null when it runs across streams).
 */
export interface PageAnswer {
  readonly place: number | null;
  readonly box: Rect;
  readonly text: string;
  readonly ink: Rect;
  readonly drawn: string;
  readonly in: { readonly stream: ObjRef; readonly from: number; readonly to: number } | null;
}
/** A box, a row of character boxes or a tick square a page prints for an answer (places.ts), with its anchor. */
export interface PagePlace extends PlaceFound {
  readonly anchor: AnchorId;
}
export interface TextSpan {
  readonly text: string;
  /** The font dictionary PDFium drew with; null when its name matches no font of the page's resources. */
  readonly font: ObjRef | null;
  readonly size: number;
  readonly bold: boolean;
  /** "#rrggbb", the fill. */
  readonly color: string;
  readonly rect: Rect;
  /** PDFium character indexes. */
  readonly chars: { readonly first: number; readonly count: number };
  /**
   * Each UTF-16 unit of `text`, its glyph's left then its right in display space, as PDFium sets the glyph from its
   * font's widths; a space the read put between words spans the gap between them.
   */
  readonly xs: readonly number[];
  /** How far its baseline is over its line's, in points: a superscript's is over it, a subscript's under, below 0. */
  readonly rise: number;
}
export interface TextLine {
  readonly rect: Rect;
  /** Its baseline across its direction, in display space: a printed note's first line is set on it. */
  readonly base: number;
  readonly dir: 0 | 90 | 180 | 270;
  /** Its letters are turned between two quarters, so its rectangle holds more than it draws. */
  readonly aslant?: true;
  /** Render mode 3. */
  readonly invisible: boolean;
  readonly spans: readonly TextSpan[];
  /** The line's words as its block's text joins them, so a block's text is its lines' texts joined by one space. */
  readonly text: string;
  /** The spans of `text` a later opaque fill or image hides. */
  readonly covered: readonly { readonly from: number; readonly to: number }[];
  /** Those one hides in part, given where it does. */
  readonly cut?: readonly { readonly from: number; readonly to: number }[];
}
export interface TextBlock {
  readonly anchor: AnchorId;
  readonly kind: PdfBlockKind;
  readonly rect: Rect;
  /** Indexes into the page's lines. */
  readonly lines: readonly number[];
  readonly text: string;
  /** The structure element's type when tagged: "H1", "P", "LI", "Table". */
  readonly tag: string | null;
  /** The fields whose label finder used its lines: fb folds such a block into the page's form area. */
  readonly fields: readonly AnchorId[];
}

/**
 * What an anchor names. core/anchors/pdf.ts mints them at first open and keeps them through every version the core
 * writes; the reader only asks, so core/pdf holds no second mint.
 */
export type PdfAnchorKey =
  | { readonly kind: "field"; readonly ref: ObjRef }
  | { readonly kind: "block"; readonly page: PageKey; readonly block: number }
  | {
      readonly kind: "note";
      readonly page: PageKey;
      readonly ref: ObjRef;
      readonly nm: string | null;
    }
  | { readonly kind: "bookmark"; readonly ref: ObjRef }
  /** A black box the page's content draws, by its place among the page's boxes. */
  | { readonly kind: "box"; readonly page: PageKey; readonly box: number }
  /** A place the page prints for an answer, by its order among the page's places. */
  | { readonly kind: "place"; readonly page: PageKey; readonly place: number }
  | { readonly kind: "page"; readonly page: PageKey };
/** What a key's piece says of itself beside its number in the file, which another program's save can change. */
export interface PdfPieceName {
  /** A field's name, a note's, a block's words, the words that ask for an answer. */
  readonly words: string;
  /** The words before it, or its page. */
  readonly before: string;
}
export interface PdfAnchors {
  /** `name` is heard at the first ask for a key. */
  anchorOf(key: PdfAnchorKey, name?: PdfPieceName): AnchorId;
}

/** A terminal field as the AcroForm tree names it: what signatures, widgets and hidden facts need before the form. */
export interface TerminalField {
  readonly ref: ObjRef;
  /** Partial names joined by ".". */
  readonly fullName: string;
  /** /FT, inherited: "Tx", "Btn", "Ch", "Sig"; null when no level names one. */
  readonly type: string | null;
  /** /Ff, inherited. */
  readonly flags: number;
  /** The widget annotations: the field itself when it is merged with its one widget. */
  readonly widgets: readonly ObjRef[];
}

/** What the form reader is given: the file and engine, and what this reader found first. */
export interface PdfFormInput {
  readonly doc: ObjectDoc;
  readonly engine: EngineDoc;
  readonly pages: readonly PageModel[];
  readonly fields: readonly TerminalField[];
  readonly signatures: readonly SignatureModel[];
  readonly anchors: PdfAnchors;
}
/** labelLines: the page lines the label finder used, by 0-based page and line index, which mark their blocks. */
export interface FormRead {
  readonly form: FormModel;
  readonly labelLines: readonly {
    readonly page: number;
    readonly line: number;
    readonly field: AnchorId;
  }[];
}
/** core/pdf/form: the field tree read against the pages and signatures found first. null: no AcroForm. */
export type PdfFormReader = (input: PdfFormInput) => Promise<FormRead | null>;
