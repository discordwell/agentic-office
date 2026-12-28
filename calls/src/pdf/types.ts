// What a program gives and gets of a PDF. What is in one has a place and not only an order: each line stands on a page, in
// a box, and carries its data; and the edits say where a person clicked, dragged or typed.
import type { Box, ChangeBase, ChangedBase, ClashBase, ComparedBase, JoinedBase, LineBase, ReadingBase } from "../types.ts";

/** A place in points from the top left corner of the page as a viewer shows it, turned as the file turns it. */
export type Point = readonly [x: number, y: number];

interface OnPage extends LineBase {
  /** From 1. */
  readonly page: number;
  /** A field's full name in the form, "boat.name"; null for what is no field. */
  readonly field: string | null;
  /** From the top left corner of the page as it is shown. Null for a page's own line. */
  readonly box: Box | null;
}

/** A heading, a paragraph, an item or a table that a page prints. */
export interface PdfWords extends OnPage {
  readonly part: "words";
  /** `# Berths` for a heading, a table's cells parted by ` | ` and its rows by ` · `. */
  readonly text: string;
  readonly field: null;
  readonly box: Box;
  /** A box for each printed line of it. */
  readonly boxes: readonly Box[];
}

export interface PdfField extends OnPage {
  readonly part: "fields";
  /** `Boat [required]: Heron`, `Berth [one of: North | South]: South`, `Insured: checked`. */
  readonly text: string;
  readonly field: string;
  /** The first of `places`. */
  readonly box: Box | null;
  readonly kind: "text" | "checkbox" | "radio" | "dropdown" | "list" | "signature" | "button";
  /** The words a person reads beside it, else its tooltip; null where it has neither. */
  readonly label: string | null;
  /** True or false for a checkbox, a list for one that takes several choices, null where it is empty. */
  readonly value: string | boolean | readonly string[] | null;
  /** The value as the field shows it: "£1,240.00" of "1240". */
  readonly shown: string;
  /** What it can be set to; none for a text or a checkbox. */
  readonly choices: readonly { readonly value: string; readonly shown: string }[];
  /** Everywhere it shows, a radio button with the choice it stands for; none for one that shows nowhere. */
  readonly places: readonly { readonly page: number; readonly box: Box; readonly choice?: string }[];
  readonly required: boolean;
  /** Why `change` does not write it, as that a signature locks it or the form works it out; null where it does. */
  readonly fixed: string | null;
  /** The most characters it takes; null for any number. */
  readonly most: number | null;
  readonly multiline: boolean;
  /** Another text than its choices may be typed. */
  readonly typed: boolean;
  /** Several of its choices may stand at once. */
  readonly several: boolean;
  /** How its text is read, "format dd/mm/yyyy" or "number with 2 decimals"; null for any text. */
  readonly format: string | null;
}

export type PdfMarkKind =
  /** An icon whose words open at a click. */
  | "note"
  /** Words written on the page, as a viewer's typewriter writes them. */
  | "words"
  /** A tick or a cross, "✓" or "✗" its words. */
  | "tick"
  | "picture"
  | "highlight"
  | "underline"
  | "strikeout"
  | "squiggly"
  /** "APPROVED" in a frame, and its like. */
  | "stamp"
  | "drawing"
  | "shape"
  | "caret"
  | "file"
  /** A box somebody marked for blacking out: what is under it is still there. */
  | "redaction"
  | "other";

/** What lies on a page and can be taken off it again. */
export interface PdfMark extends OnPage {
  readonly part: "marks";
  /** `page 1, highlight on "two days", by Ann Teal, 2027-03-02: Three?` */
  readonly text: string;
  readonly field: null;
  readonly box: Box;
  readonly kind: PdfMarkKind;
  /** The name the file gives it (`/NM`), the same in every copy of the file; null where it gives none. */
  readonly id: string | null;
  /** A box for each line of words that a highlight or its like lies on; none for another kind. */
  readonly boxes: readonly Box[];
  readonly author: string | null;
  /** When it was last changed, "2027-03-02T09:00:00Z"; null where the file does not say. */
  readonly date: string | null;
  /** What it says; "" where it says nothing. */
  readonly words: string;
  /** The page's words it lies on; null where it lies on none. */
  readonly on: string | null;
  /** "#rrggbb" */
  readonly colour: string | null;
  /** The line of the mark it answers. */
  readonly answers: string | null;
  /** No viewer shows it. */
  readonly hidden: boolean;
}

/** A line of text that stands on many pages as a part of them, as a page number does. */
export interface PdfRunning extends OnPage {
  readonly part: "running";
  /** `stamp on pages 1-9, bottom centre, 9 pt, numbered: Page 1` */
  readonly text: string;
  readonly field: null;
  /** On the first of its pages. */
  readonly box: Box;
  readonly words: string;
  readonly pages: readonly number[];
  readonly at: PageEdge;
  /** The number it ends with goes up by one from page to page; `words` are the first page's. */
  readonly numbered: boolean;
  readonly size: number;
}
export type PageEdge =
  | "top left"
  | "top centre"
  | "top right"
  | "middle left"
  | "centre"
  | "middle right"
  | "bottom left"
  | "bottom centre"
  | "bottom right";

export interface PdfPage extends OnPage {
  readonly part: "pages";
  /** `page 3 · A4 portrait · 212 words: "Mooring licence…"` */
  readonly text: string;
  readonly field: null;
  readonly box: null;
  /** What a viewer calls it, "iv"; null where that is its number. */
  readonly label: string | null;
  /** In points, as it is shown. */
  readonly width: number;
  readonly height: number;
  /** How far the file turns it, clockwise. */
  readonly turn: 0 | 90 | 180 | 270;
  /** "scanned": a picture of words that nobody can search. "recognised": such a picture with its words under it. Null where the page was not read. */
  readonly holds: "words" | "scanned" | "recognised" | "drawing" | "nothing" | null;
}

export type PdfLine = PdfWords | PdfField | PdfMark | PdfRunning | PdfPage;
export type PdfPart = PdfLine["part"];

export type PdfTarget =
  | { readonly url: string }
  /** `y`: how far down the page; null for the page as a whole. */
  | { readonly page: number; readonly y: number | null }
  /** What else it does: "runs a script", "opens another file". */
  | { readonly does: string };

export interface PdfHeading {
  readonly title: string;
  /** Null where it leads nowhere. */
  readonly to: PdfTarget | null;
  readonly under: readonly PdfHeading[];
}

export interface PdfSignature {
  /** The field it stands in; null for one that is in none. */
  readonly field: string | null;
  /** "certification": it says what may be changed after it. "rights": it lets a viewer save what is filled in. */
  readonly kind: "signature" | "certification" | "timestamp" | "rights";
  /** The name in it. Whether it is that person's is not checked here. */
  readonly by: string | null;
  readonly date: string | null;
  readonly reason: string | null;
  /** The bytes it signs are as they were signed; null where it is of a kind not read here. */
  readonly intact: boolean | null;
  /** The file goes on after what it signs. */
  readonly addedSince: boolean;
}

export interface PdfFacts {
  readonly title: string | null;
  readonly author: string | null;
  /** "en-GB"; null where the file names none. */
  readonly language: string | null;
  readonly signatures: readonly PdfSignature[];
  /** What the signatures and the file's own lock leave a person to do. `change` refuses the rest. */
  readonly may: { readonly fill: boolean; readonly mark: boolean; readonly words: boolean; readonly pages: boolean };
  /** It is encrypted, and opens without a password. One that asks for a password is refused as `encrypted`. */
  readonly locked: boolean;
  /** Why `change` writes nothing at all into it, as into a form that is a program; null where it does. */
  readonly fixed: string | null;
  /** How many scripts it holds. None is run here. */
  readonly scripts: number;
  readonly attached: readonly {
    readonly name: string;
    readonly bytes: number;
    /** "text/csv"; null where the file does not say. */
    readonly type: string | null;
    /** The line of the mark it hangs on; null for one of the whole file. */
    readonly mark: string | null;
  }[];
  readonly links: readonly { readonly page: number; readonly box: Box; readonly words: string; readonly to: PdfTarget }[];
  readonly outline: readonly PdfHeading[];
  /** Words that a page holds and nobody sees on it: white on white, drawn invisible, or past the page's edge. The first of them. */
  readonly unseen: readonly { readonly page: number; readonly words: string; readonly why: "white" | "invisible" | "outside" }[];
  /** How many earlier states of the file its bytes hold, each with all that was in it then. */
  readonly earlier: number;
}

export interface PdfReading extends ReadingBase {
  readonly format: "pdf";
  readonly lines: readonly PdfLine[];
  readonly facts: PdfFacts;
}

/** A page of the file after the edit. */
export type PageAsked =
  /** One of the file's, as it is or turned further clockwise. */
  | number
  | { readonly page: number; readonly turn?: 90 | 180 | 270 }
  /** One of another PDF, or all of them where `page` is left out. */
  | { readonly from: Uint8Array; readonly page?: number; readonly turn?: 90 | 180 | 270 }
  /** A new one with nothing on it, as large as the one before it where no size is given. */
  | { readonly blank: true; readonly width?: number; readonly height?: number };

/** `page` is a page of the file as it was given, in every edit. */
export type PdfEdit =
  /** The line's new text, as a `PdfLine` writes it. */
  | { readonly line: string; readonly text: string }
  /** New printed lines under a printed one, a line for each line of `text`; under a page's own line, at the head of that page. `# ` before the words makes a heading. */
  | { readonly after: string; readonly text: string }
  /** The mark, the printed line, the running line or the page goes. */
  | { readonly remove: string }
  /** Null empties the field. A choice is named by its value or by the word it shows. */
  | { readonly field: string; readonly value: string | number | boolean | readonly string[] | null }
  /**
   * Words where a person clicked, in the size and typeface of the page's words there unless `size` is given: `at` is the
   * left end of their first line, halfway up. With `width` they go on to the next line where they are longer.
   */
  | { readonly page: number; readonly at: Point; readonly text: string; readonly size?: number; readonly width?: number; readonly colour?: string }
  /** A tick or a cross in the printed box round `at`, or with its middle there. */
  | { readonly page: number; readonly at: Point; readonly tick: "tick" | "cross"; readonly size?: number; readonly colour?: string }
  /** A PNG or a JPEG, as of a signature, with its top left corner at `at`. Its height follows from its width. */
  | { readonly page: number; readonly at: Point; readonly picture: Uint8Array; readonly width: number }
  /** An icon with its top left corner at `at`, whose words open at a click. */
  | { readonly mark: "note"; readonly page: number; readonly at: Point; readonly words: string; readonly colour?: string }
  /** "APPROVED" in a frame, with its top left corner at `at`. */
  | { readonly mark: "stamp"; readonly page: number; readonly at: Point; readonly words: string; readonly width?: number; readonly colour?: string }
  /** The page's words marked: those of `on`, the `nth` time the page has them (from 1), or what a person dragged over. */
  | {
      readonly mark: "highlight" | "underline" | "strikeout" | "squiggly";
      readonly page: number;
      readonly on: string | readonly Box[];
      readonly nth?: number;
      readonly words?: string;
      readonly colour?: string;
    }
  | { readonly answer: string; readonly words: string }
  /** What is given of a mark is so from now on, and the rest of it stays: moved, made larger, worded otherwise. */
  | { readonly line: string; readonly page?: number; readonly box?: Box; readonly words?: string; readonly colour?: string }
  /**
   * A mark as another state of the file has it, where its line is `back`: put back with its answers, or without them where
   * it comes `alone`, moved back, worded back.
   */
  | { readonly back: string; readonly from: Uint8Array; readonly alone?: boolean }
  /** All the pages the file has from now on, in their order. One that is not named goes. */
  | { readonly pages: readonly PageAsked[] }
  /** A line of text on many pages, as a part of them. */
  | {
      readonly running: string;
      readonly pages: readonly number[];
      readonly at: PageEdge;
      readonly numbered?: boolean;
      readonly size?: number;
    }
  /**
   * Words, on one page or wherever the file has them, or what lies under the boxes, gone from the file for good and black
   * in their place. A list of texts is each of them: one that the file does not have refuses the edit, by its place in it.
   */
  | { readonly blackOut: string | readonly string[]; readonly page?: number }
  | { readonly blackOut: readonly (string | Box)[]; readonly page: number };

/** A field's value, and the words it shows of it: "2027-05-04" and "4 May 2027". */
export type PdfHeld = Pick<PdfField, "value" | "shown">;

export interface PdfChange extends ChangeBase {
  /** "format": it says the same, and looks otherwise. "moved": it has another place or size. "blacked_out": words gone for good. */
  readonly kind: "text" | "added" | "removed" | "format" | "moved" | "blacked_out";
  /** "file": what the file says of itself beside its pages, `title: Berths`, `bookmark: Berths`, `attached: map.pdf`. */
  readonly part: PdfPart | "file";
  /** Null for the "file". */
  readonly line: string | null;
  /** In the file given back; for what was taken out, in the file given. Null for the "file". */
  readonly page: number | null;
  readonly field: string | null;
  readonly box: Box | null;
  /** Of a field: what it held before and what it holds now, without its label and what else its line says. Null for any other line, and where there was no field. */
  readonly held: PdfHeld | null;
  readonly holds: PdfHeld | null;
  /** Of what was moved: where it stood in the file given. */
  readonly from?: { readonly page: number; readonly box: Box | null };
}

export interface PdfChanged extends ChangedBase {
  readonly format: "pdf";
  readonly changes: readonly PdfChange[];
  /**
   * "whole": the file was written anew, and nothing the edits replaced or took out is left in it. "added": the bytes
   * given stand first, as they were, and the changes after them, so that signatures hold; what was replaced can still
   * be found there. "as_given": nothing changed.
   */
  readonly written: "whole" | "added" | "as_given";
}

export interface PdfCompared extends ComparedBase {
  readonly format: "pdf";
  readonly changes: readonly PdfChange[];
}

export interface PdfClash extends ClashBase {
  readonly part: PdfPart | null;
  /** In the file given back. */
  readonly page: number | null;
  readonly field: string | null;
}

export interface PdfJoined extends JoinedBase {
  readonly format: "pdf";
  readonly changes: readonly PdfChange[];
  readonly clashes: readonly PdfClash[];
  readonly differs: readonly PdfChange[];
}
