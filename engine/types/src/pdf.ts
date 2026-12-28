// PDF units, coordinates and operations, beside DocOp, SheetOp and DeckOp so any package reaches them with the other
// types. Every type a PdfOp names lives here; the schemas are in engine/contracts/src/pdf/ops.ts. The deck owns the
// name Box, so a PDF's stored rectangle is PdfBox, and a page place PagePlace.
import type { Brand } from "@agentic-office/ids";
import type { AnchorId, FileId } from "./ids.ts";

/** "o12": the page dictionary's object number in the version the session opened; "n3": a page this turn inserted. Never on the wire. */
export type PageKey = Brand<string, "PageKey">;
/** "12 0": an object's number and generation. */
export type ObjRef = Brand<string, "ObjRef">;
/** A signature dictionary's object number, or "ur3" for usage rights. */
export type SigKey = Brand<string, "SigKey">;
/** User space as the file stores it, [x0, y0, x1, y1]: what the writer writes. */
export type PdfBox = readonly [number, number, number, number];
/** Display space in points: the crop box with /Rotate applied, origin at the top left, y growing down. */
export interface Rect {
  readonly x0: number;
  readonly top: number;
  readonly x1: number;
  readonly bottom: number;
}
/** 1-based positions in one draft. */
export interface PageSpan {
  readonly first: number;
  readonly last: number;
}
/** `normalized`: the text as the spans print it, so the caller can tell a repaired "p3" from "3". */
export type ParsedPages =
  | { readonly ok: true; readonly spans: readonly PageSpan[]; readonly normalized: string }
  | {
      readonly ok: false;
      readonly given: string;
      readonly why: "syntax" | "beyond_document" | "reversed" | "empty";
      readonly didYouMean: string | null;
    };

const PAGE_WORD = /^(?:pages?|pp?\.?)\s*/iu;
const RANGE = /^(\d+)\s*(?:-|–|—|to|\.\.)\s*(?:(?:pages?|pp?\.?)\s*)?(\d+)$/iu;

/** One part of a list: "3", "3-5", or "page 3", "p3" and "pages 3 to 5", repaired. */
function spanOf(part: string): PageSpan | null {
  const text = part.trim().replace(PAGE_WORD, "");
  if (/^\d+$/u.test(text)) return { first: Number(text), last: Number(text) };
  const m = RANGE.exec(text);
  return m === null ? null : { first: Number(m[1]), last: Number(m[2]) };
}
const printed = (s: PageSpan): string =>
  s.first === s.last ? `${s.first}` : `${s.first}-${s.last}`;

/** "3", "3-5", "1,4,7-9" in a draft of `count` pages; page words and "to" are repaired, never guessed past. */
export function parsePages(text: string, count: number): ParsedPages {
  const given = text;
  if (text.trim() === "") return { ok: false, given, why: "empty", didYouMean: null };
  const spans = text.split(",").map(spanOf);
  if (spans.some((s) => s === null || s.first < 1))
    return { ok: false, given, why: "syntax", didYouMean: null };
  const found = spans as readonly PageSpan[];
  if (found.some((s) => s.first > s.last)) {
    const fixed = found.map((s) =>
      printed({ first: Math.min(s.first, s.last), last: Math.max(s.first, s.last) }),
    );
    return { ok: false, given, why: "reversed", didYouMean: fixed.join(",") };
  }
  if (found.some((s) => s.last > count)) {
    const inside = found
      .filter((s) => s.first <= count)
      .map((s) => printed({ ...s, last: Math.min(s.last, count) }));
    return {
      ok: false,
      given,
      why: "beyond_document",
      didYouMean: inside.length === 0 ? null : inside.join(","),
    };
  }
  return { ok: true, spans: found, normalized: found.map(printed).join(",") };
}

/**
 * Words named by quoting them: `page` and `quote`, with `occurrence` when the quote occurs there more than once, or
 * `every`; `block` narrows it. With no page the whole file is searched and the quote must match once.
 */
export interface QuoteRef {
  readonly page: number | null;
  readonly block: AnchorId | null;
  readonly quote: string;
  readonly occurrence: number | null;
  readonly every: boolean;
}

export type FillValue =
  | { readonly t: "text"; readonly text: string }
  /** A number by its value, whatever marks the field writes one with. */
  | { readonly t: "number"; readonly value: number }
  | { readonly t: "check"; readonly on: boolean }
  | { readonly t: "choose"; readonly exports: readonly string[] }
  | { readonly t: "clear" };
/** PDFium character indexes on one page in draft `base`. */
export interface CharRun {
  readonly page: PageKey;
  readonly first: number;
  readonly count: number;
}
/** A clockwise turn of a page as a reader sees it, on top of the turn it has. */
export type PageTurn = 0 | 90 | 180 | 270;
/** A handout's paper, portrait. */
export type HandoutPaper = "A4" | "Letter";
export type SlidesPerPage = 1 | 2 | 3 | 4 | 6 | 9;
/** A deck's slides on pages: one a page at the slide's size, a handout of several a sheet, or a notes page a slide. */
export type DeckPages =
  | { readonly as: "slides" }
  | {
      readonly as: "handout";
      readonly perPage: SlidesPerPage;
      readonly lines: boolean;
      /** null: by the deck's language, Letter where its tag names the US or Canada, else A4. */
      readonly paper: HandoutPaper | null;
    }
  | { readonly as: "notes" };
/** How a Word file, workbook or deck is drawn as PDF pages: the print settings a person asks for. */
export type PrintSettings =
  | { readonly kind: "deck"; readonly pages: DeckPages; readonly hidden: boolean }
  | {
      readonly kind: "workbook";
      /** The sheets drawn, in tab order; null: every visible sheet. */
      readonly sheets: readonly string[] | null;
      /** The file's own scale and breaks, with no sheet fitted to one page wide. */
      readonly asSet: boolean;
    }
  | { readonly kind: "word"; readonly withChanges: boolean }
  /** A picture file, a page a picture; null: the paper it is a scan of, else that of the pages it joins. */
  | { readonly kind: "picture"; readonly paper: HandoutPaper | null };
/**
 * One page of a page list: a page of the file by its key, or of an attached file by its number there. An attached
 * Word file, workbook, deck or picture is `drawn` as PDF pages first, and `page` is a page of that drawing.
 */
export type ListedPage =
  | { readonly own: PageKey; readonly turn: PageTurn }
  | {
      readonly file: FileId;
      readonly page: number;
      readonly turn: PageTurn;
      readonly drawn?: PrintSettings;
    };
/** A page with nothing on it: its paper and which way up; null: as the page beside it. */
export interface BlankPage {
  readonly paper: HandoutPaper | null;
  readonly landscape: boolean | null;
  /** Its width and height in points, in place of a paper. */
  readonly size?: readonly [number, number];
}
/** A page a page list asks for: one there is, or a new blank one. */
export type AskedPage = ListedPage | { readonly blank: BlankPage };
export type MarkTarget =
  | { readonly text: readonly CharRun[]; readonly quoted: string }
  | { readonly area: { readonly page: PageKey; readonly rect: Rect } }
  | { readonly field: AnchorId }
  | { readonly note: AnchorId }
  | { readonly page: PageKey }
  | { readonly property: string }
  | { readonly attachment: string };

/**
 * What a new note is about: a field, or quoted words on a page, in display points from the page's top left: where the
 * words start, and their box on each line they cross.
 */
export type NotePlace =
  | { readonly field: AnchorId }
  | {
      readonly page: PageKey;
      readonly x: number;
      readonly top: number;
      readonly words: readonly Rect[];
      readonly quoted: string;
      /** A black box the note is about, by its place among the page's boxes: no quads, so what it hides is not read. */
      readonly box?: number;
      /** A place the page prints for an answer, by its order among the page's places: a printed note goes inside it. */
      readonly place?: number;
      /** A place of the page and nothing on it: a height of the page, or level with a line, near its right edge. */
      readonly spot?: boolean;
      /** The note marks the place just after the words, where words were taken out or go in. */
      readonly after?: boolean;
      /** The words are highlighted or underlined, the note's text on that mark, in place of an icon beside them. */
      readonly mark?: NoteMark;
    };

/** How a note about particular words marks them. */
export type NoteMark = "highlight" | "underline";

/**
 * The colours a printed note prints in, each clear on paper, red, the default, for warnings; a mark or an icon takes
 * them too, so its colour says what its note finds.
 */
export const NOTE_INKS = ["red", "blue", "green", "purple", "orange"] as const;
export type NoteInk = (typeof NOTE_INKS)[number];

/** Where a stamp sits on a page as it is shown: a corner, an edge's middle, or the centre. */
export type StampAt =
  | "top left"
  | "top centre"
  | "top right"
  | "middle left"
  | "centre"
  | "middle right"
  | "bottom left"
  | "bottom centre"
  | "bottom right";
export const STAMP_PLACES: readonly StampAt[] = [
  "top left",
  "top centre",
  "top right",
  "middle left",
  "centre",
  "middle right",
  "bottom left",
  "bottom centre",
  "bottom right",
];
/**
 * A line of text printed on pages as part of their content: the same on each, or `numbered`, the number it ends with
 * counting up one a page in page order with its digits kept. `size` in points.
 */
export interface StampSpec {
  readonly pages: readonly PageKey[];
  readonly at: StampAt;
  readonly text: string;
  readonly numbered: boolean;
  readonly size: number;
}

/** A colour's red, green and blue, from 0 to 1. */
export type Rgb = readonly [number, number, number];
/**
 * A mark laid where a person clicked or dragged, in display points. `at` is the top left corner of a note's icon, a stamp
 * and a picture, the middle of a tick, and the left end of a line of words, halfway up. A size, a width or a colour that
 * is null is the kind's own, or the page's near by. `picture` names one the caller gives beside the batch.
 */
export type LaidMark =
  | { readonly kind: "note"; readonly at: LaidAt; readonly text: string; readonly colour: Rgb | null }
  | { readonly kind: QuadMark; readonly quads: readonly Rect[]; readonly text: string; readonly colour: Rgb | null }
  | { readonly kind: "stamp"; readonly at: LaidAt; readonly text: string; readonly width: number | null; readonly colour: Rgb | null }
  | { readonly kind: "words"; readonly at: LaidAt; readonly text: string; readonly size: number | null; readonly width: number | null; readonly colour: Rgb | null }
  | { readonly kind: "tick"; readonly sign: "tick" | "cross"; readonly at: LaidAt; readonly size: number | null; readonly colour: Rgb | null }
  | { readonly kind: "picture"; readonly at: LaidAt; readonly width: number; readonly picture: string };
export type QuadMark = "highlight" | "underline" | "strikeout" | "squiggly";
export interface LaidAt {
  readonly x: number;
  readonly top: number;
}

/**
 * One operation in the core's terms: pages are keys, fields, notes, bookmarks and marks are anchors, and a quote is
 * resolved to character runs of draft `base`.
 */
export type PdfOp =
  | {
      readonly op: "fill";
      readonly field: AnchorId;
      readonly value: FillValue;
      readonly expect: string | boolean | null;
      /** The value is a person's own: only the field's format says what it takes, and not what its label asks for. */
      readonly asGiven?: true;
    }
  | {
      readonly op: "markup";
      readonly kind: "note" | "highlight" | "underline" | "strikeout";
      readonly at: readonly CharRun[];
      readonly text: string | null;
    }
  | { readonly op: "reply"; readonly to: AnchorId; readonly text: string; readonly expect: string }
  | { readonly op: "remove_note"; readonly note: AnchorId; readonly expect: string }
  /**
   * A sticky note with its popup, or with `printed` its text in a box on the page, or the words it marks; in `ink`, a
   * printed note's text red when none, a mark or an icon its kind's own colour (core/pdf/notes/marked.ts): `note` adds
   * one, `edit_note` changes the text of one of ours, and with `ink` its colour, as what the note finds changes.
   */
  | {
      readonly op: "note";
      readonly on: NotePlace;
      readonly text: string;
      readonly printed: boolean;
      readonly ink?: NoteInk;
    }
  | {
      readonly op: "edit_note";
      readonly note: AnchorId;
      readonly text: string;
      readonly expect: string;
      readonly ink?: NoteInk;
    }
  /** `stamp` prints one on its pages; `unstamp` takes out the one the base has at that place with those texts. */
  | { readonly op: "stamp"; readonly stamp: StampSpec }
  | { readonly op: "unstamp"; readonly stamp: StampSpec }
  /**
   * An answer written into a place a page prints for one, by the place's order among the page's places, as part of the
   * page's content: `text` in place of the one ao wrote there, whose text `was` holds (null for an empty place);
   * `text` null takes that one out.
   */
  | {
      readonly op: "answer";
      readonly page: PageKey;
      readonly place: number;
      readonly text: string | null;
      readonly was: string | null;
    }
  /** A mark laid at a place, under the name `nm` that the caller gives it. */
  | { readonly op: "lay"; readonly page: PageKey; readonly nm: string; readonly mark: LaidMark }
  /** What is given of a mark there is, anybody's, is so from now on: its words, colour, page and box. */
  | {
      readonly op: "relay";
      readonly note: AnchorId;
      readonly text?: string;
      readonly colour?: Rgb;
      readonly page?: PageKey;
      readonly rect?: Rect;
    }
  /** A mark as a file the caller gives beside the batch, `from`, has it, on `page`, in place of `note` where that is there. */
  | { readonly op: "put_back"; readonly from: string; readonly ref: ObjRef; readonly page: PageKey; readonly note: AnchorId | null }
  /** The whole list of the file's pages after the op, in order: the same list sent twice changes nothing. */
  | { readonly op: "pages"; readonly pages: readonly AskedPage[] }
  | {
      readonly op: "bookmark";
      readonly change:
        | { readonly add: string; readonly page: PageKey }
        | { readonly rename: AnchorId; readonly to: string; readonly expect: string }
        | { readonly remove: AnchorId; readonly expect: string };
    }
  | { readonly op: "mark"; readonly target: MarkTarget; readonly reason: string | null }
  | { readonly op: "withdraw_mark"; readonly mark: AnchorId }
  | { readonly op: "fix_text"; readonly at: CharRun; readonly to: string };
