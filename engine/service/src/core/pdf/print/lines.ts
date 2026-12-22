// A new line of a page's file and what became of it: what it says, where it goes, and as what it was printed or why not.
import { roman } from "../read/labels.ts";
import type { Page } from "../words/page.ts";
import type { Goes } from "./annots.ts";
import type { SetText } from "./choose.ts";
import type { Look } from "./look.ts";
import type { PlacedRow } from "./place.ts";
import type { Piece } from "./set-like.ts";

/** A new line of a page's file: what it follows, its words, and what it says of its place and look. */
export interface NewLine {
  /** From 1. */
  readonly page: number;
  /** The block of the page it follows, from 0, or none at the page's start; `after`: the new line it follows, if one. */
  readonly under: number | null;
  readonly after: NewLine | null;
  readonly text: string;
  /** The page number of a contents entry, whose title `text` is; null for a line of words. */
  readonly number: string | null;
  /** 1: after one "#", the heading that opens a page where it is its first line; 2: after more, one under that; 0: text. */
  readonly heading: 0 | 1 | 2;
  readonly said: Said;
  /** The row of the block, or of a heading its line, that it goes under, from 0, -1 for over the first; null after the block. */
  readonly row: number | null;
  /** The words of each cell of a row, parted by " | "; null for a line with none. */
  readonly cells: readonly string[] | null;
  /** The page prints its title already, and it is asked to have the number of an entry. */
  readonly mends?: boolean;
}
/** A contents entry's words. */
export interface EntryWords {
  readonly title: string;
  readonly number: string;
}
/** A title with its page number after it. */
export const NUMBERED: RegExp = /^(.*?\S)\s+(\d{1,4}|[ivxlc]+)$/u;
const ROMANS: ReadonlyMap<string, number> = new Map(Array.from({ length: 200 }, (_, k) => [roman(k + 1), k + 1]));
/** A page number's value, in figures or as "iv"; null for no number. */
export const figure = (s: string): number | null => (/^\d{1,4}$/u.test(s) ? Number(s) : (ROMANS.get(s.toLowerCase()) ?? null));

/** A new line as an entry of a contents list; null for one that ends in no page number. */
export function entryOfLine(l: NewLine): EntryWords | null {
  if (l.number !== null) return { title: l.text, number: l.number };
  const [first, last, more] = l.cells ?? [];
  if (first !== undefined && last !== undefined) {
    const number = last.replace(/^[\s.…·_‥]+/u, "");
    return more === undefined && figure(number) !== null ? { title: first, number } : null;
  }
  const [, title, number] = NUMBERED.exec(l.text) ?? [];
  return title === undefined || number === undefined ? null : { title, number };
}

/** What a line says of itself; null for what it leaves to the lines round it. */
export interface Said {
  /** Percents of the page as it is shown, to the top of the letters and to their left. */
  readonly down: number | null;
  readonly across: number | null;
  readonly side: "left" | "right" | "centre" | null;
  readonly size: number | null;
  /** "#rrggbb". */
  readonly colour: string | null;
  readonly bold: boolean | null;
  readonly italic: boolean | null;
  readonly font: string | null;
}

export type NewRefusal =
  /** Letters no font of the file or the machine holds. */
  | { readonly why: "letters"; readonly missing: readonly string[] }
  /** Letters that join, stack or run to the left, which ao does not set. */
  | { readonly why: "shaped"; readonly missing: readonly string[] }
  /** On a scan, whose picture's words ao cannot keep clear of, and it says no place. */
  | { readonly why: "where" }
  /** A word wider than the paper's text, at this size. */
  | { readonly why: "wide"; readonly size: number }
  /** Cells, where the page has no row of as many beside the line. */
  | { readonly why: "cells" }
  /** An entry the page has already with another number, or with none and no entry beside it to set one like. */
  | { readonly why: "there"; readonly says: string | null }
  /**
   * What the page has where the line would stand, the foot of the file's text among it, and how far down it would stand
   * free; `lines`: by how many lines what stands under it could go down for it, null where nothing would.
   */
  | {
      readonly why: "taken";
      readonly on: { readonly words: string } | "edge" | "foot" | "drawing";
      readonly down: number;
      readonly free: number | null;
      readonly lines: number | null;
    };

export interface Printed {
  readonly line: NewLine;
  readonly look: Look;
  /** The rows of letters it makes, one under the other. */
  readonly rows: readonly PlacedRow[];
  /** Its letters as they are drawn, or for a line the page has already as they would be. */
  readonly pieces: readonly Piece[];
  /** For an entry the page has already, those of its pieces that it lacks, which alone are drawn; null for a new line. */
  readonly lacks: readonly Piece[] | null;
  readonly size: number;
  /** How far down the page its letters' top is, in whole percents. */
  readonly down: number;
  /** How far what stands under it went down for it, in points. */
  readonly by: number;
  /** What it has as the contents entry beside it has; null for a line that is no entry. */
  readonly goes: Goes | null;
  readonly instead: SetText["instead"];
  /** The fonts it is set in: a family of the machine's, or a font of the file's by its name there. */
  readonly fonts: readonly string[];
}
/** A line that runs in the margins of the file's pages: printed where theirs stands, or `there`, on the page already. */
export interface Ran {
  readonly line: NewLine;
  readonly runs: { readonly there: boolean; readonly row: "top" | "bottom" | null; readonly text: string };
}
export type NewAnswer = Printed | Ran | { readonly line: NewLine; readonly refused: NewRefusal };

export const FOOT: ReadonlySet<string> = new Set(["footer", "page_number"]);

/**
 * The place among a page's blocks of the one its file's line `under` prints, or for the page's foot of the text's last
 * over it, as a line written after the page's number goes on with the text; null at the page's start.
 */
export function blockAt(p: Page, under: number | null): number | null {
  if (under === null) return null;
  const anchor = p.blocks[under]?.view.anchor;
  const k = p.page.blocks.findIndex((b) => b.anchor === anchor);
  const at = k < 0 ? Math.min(under, p.page.blocks.length - 1) : k;
  if (!FOOT.has(p.page.blocks[at]?.kind ?? "")) return at;
  const last = p.page.blocks.slice(0, at).findLastIndex((b) => !FOOT.has(b.kind) && b.kind !== "header");
  return last < 0 ? at : last;
}
